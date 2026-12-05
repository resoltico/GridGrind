package main

import (
	"bytes"
	"crypto/rand"
	"crypto/sha256"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"runtime"
	"sort"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
)

const maxRecord = 8 << 20
const maxOwned = 16384

type directoryKey struct {
	Volume uint32
	High   uint32
	Low    uint32
}

type ownerRecord struct {
	Schema int
	Parent directoryKey
	Target string
}

type ownedEntry struct {
	Name      string
	Directory bool
	Size      int64        `json:",omitempty"`
	SHA256    string       `json:",omitempty"`
	Key       directoryKey `json:",omitzero"`
}

type generationReceipt struct {
	Package identity
	Entries []ownedEntry
}

func fileInfo(handle windows.Handle) (windows.ByHandleFileInformation, error) {
	var info windows.ByHandleFileInformation
	err := windows.GetFileInformationByHandle(handle, &info)
	return info, err
}

func filesystemKey(handle windows.Handle) (directoryKey, error) {
	info, err := fileInfo(handle)
	return directoryKey{info.VolumeSerialNumber, info.FileIndexHigh, info.FileIndexLow}, err
}

func missing(err error) bool {
	return errors.Is(err, windows.STATUS_OBJECT_NAME_NOT_FOUND) ||
		errors.Is(err, windows.STATUS_OBJECT_PATH_NOT_FOUND)
}

func encodeRecord(value any) ([]byte, error) {
	data, err := json.Marshal(value)
	if err != nil {
		return nil, err
	}
	if len(data) >= maxRecord {
		return nil, fmt.Errorf("installation record exceeds its size limit")
	}
	return append(data, '\n'), nil
}

func decodeRecord(data []byte, value any) error {
	if err := json.Unmarshal(data, value); err != nil {
		return err
	}
	canonical, err := encodeRecord(value)
	if err != nil {
		return err
	}
	if !bytes.Equal(data, canonical) {
		return fmt.Errorf("installation record is not canonical")
	}
	return nil
}

func lockParent(key directoryKey, sid *windows.SID) (func(), error) {
	name, err := windows.UTF16PtrFromString(fmt.Sprintf(`Global\GridGrind-%s-%08x-%08x%08x`,
		sid.String(), key.Volume, key.High, key.Low))
	if err != nil {
		return nil, err
	}
	runtime.LockOSThread()
	mutex, err := windows.CreateMutex(nil, false, name)
	if err != nil && !errors.Is(err, windows.ERROR_ALREADY_EXISTS) {
		runtime.UnlockOSThread()
		return nil, err
	}
	wait, err := windows.WaitForSingleObject(mutex, 0)
	if err != nil || (wait != windows.WAIT_OBJECT_0 && wait != windows.WAIT_ABANDONED) {
		windows.CloseHandle(mutex)
		runtime.UnlockOSThread()
		return nil, fmt.Errorf("another operation owns the GridGrind installation")
	}
	return func() {
		windows.ReleaseMutex(mutex)
		windows.CloseHandle(mutex)
		runtime.UnlockOSThread()
	}, nil
}

func withParent(directory string, use func(windows.Handle, directoryKey, *windows.SID, *windows.SECURITY_DESCRIPTOR) error) error {
	parents, err := holdInstallParent(directory)
	if err != nil {
		return err
	}
	defer closeHandles(parents)
	parent := parents[len(parents)-1]
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		return err
	}
	sid := user.User.Sid
	if err := requirePrivate(parent, sid); err != nil {
		return err
	}
	key, err := filesystemKey(parent)
	if err != nil {
		return err
	}
	unlock, err := lockParent(key, sid)
	if err != nil {
		return err
	}
	defer unlock()
	acl, err := windows.SecurityDescriptorFromString("O:" + sid.String() + "D:P(A;OICI;FA;;;" + sid.String() + ")(A;OICI;FA;;;SY)")
	if err != nil {
		return err
	}
	return use(parent, key, sid, acl)
}

func defaultInstallParent(create bool) (string, error) {
	base, err := windows.KnownFolderPath(windows.FOLDERID_LocalAppData, 0)
	if err != nil {
		return "", err
	}
	return appDataInstallParent(base, create)
}

func appDataInstallParent(base string, create bool) (string, error) {
	parts := []string{"Programs", "GridGrind", "bin"}
	var result string
	err := withParent(base, func(parent windows.Handle, _ directoryKey, sid *windows.SID, acl *windows.SECURITY_DESCRIPTOR) error {
		var opened []windows.Handle
		defer func() { closeHandles(opened) }()
		for _, part := range parts {
			entry, err := exactEntry(parent, part, true, false)
			if missing(err) {
				if !create {
					return nil
				}
				handle, createErr := openRelative(parent, part, directoryAccess, windows.FILE_CREATE,
					windows.FILE_DIRECTORY_FILE, acl)
				if createErr == nil {
					windows.CloseHandle(handle)
				} else if !errors.Is(createErr, windows.STATUS_OBJECT_NAME_COLLISION) {
					return createErr
				}
				entry, err = exactEntry(parent, part, true, false)
			}
			if err != nil {
				return err
			}
			opened = append(opened, entry.handle)
			if err := requirePrivate(entry.handle, sid); err != nil {
				return err
			}
			parent = entry.handle
		}
		result = filepath.Join(append([]string{base}, parts...)...)
		return nil
	})
	return result, err
}

func exactEntry(parent windows.Handle, name string, directory, remove bool) (stagedEntry, error) {
	kind := uint32(windows.FILE_NON_DIRECTORY_FILE)
	access := uint32(windows.FILE_GENERIC_READ)
	share := uint32(shareWithoutDelete | windows.FILE_SHARE_DELETE)
	if directory {
		kind = windows.FILE_DIRECTORY_FILE
		access |= windows.FILE_TRAVERSE
		share = shareWithoutDelete
	}
	if remove {
		access |= windows.DELETE
		share = windows.FILE_SHARE_READ
	}
	handle, err := openShared(parent, name, access, share, windows.FILE_OPEN, kind, nil)
	if err != nil {
		return stagedEntry{}, err
	}
	if err := checkEntry(handle, name, directory); err != nil {
		windows.CloseHandle(handle)
		return stagedEntry{}, err
	}
	if remove {
		if err := requireOrdinaryStreams(handle, name, directory); err != nil {
			windows.CloseHandle(handle)
			return stagedEntry{}, err
		}
	}
	entry := stagedEntry{handle: handle}
	if !directory {
		entry.file = os.NewFile(uintptr(handle), name)
	}
	return entry, nil
}

func requireOrdinaryStreams(handle windows.Handle, name string, directory bool) error {
	// FILE_STREAM_INFO uses 8-byte alignment and returns UTF-16 bytes after the header.
	var stream struct {
		next, length     uint32
		size, allocation int64
		name             [512]uint16
	}
	err := windows.GetFileInformationByHandleEx(handle, windows.FileStreamInfo,
		(*byte)(unsafe.Pointer(&stream)), uint32(unsafe.Sizeof(stream)))
	if directory && errors.Is(err, windows.ERROR_HANDLE_EOF) {
		return nil
	}
	if err != nil || stream.next != 0 || stream.length%2 != 0 || stream.length/2 > uint32(len(stream.name)) {
		return fmt.Errorf("cannot establish ordinary NTFS data streams for %q", name)
	}
	streamName := windows.UTF16ToString(stream.name[:stream.length/2])
	if (directory && streamName != "") || (!directory && streamName != "::$DATA" && streamName != "") {
		return fmt.Errorf("unowned NTFS data stream on %q", name)
	}
	return nil
}

func checkEntry(handle windows.Handle, name string, directory bool) error {
	info, err := fileInfo(handle)
	if err != nil {
		return err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 ||
		(info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0) != directory ||
		(!directory && info.NumberOfLinks != 1) {
		return fmt.Errorf("unowned or aliased installation entry %q", name)
	}
	if directory {
		if err := diskDirectory(handle, name); err != nil {
			return err
		}
	}
	var stored [32768]uint16
	count, err := windows.GetFinalPathNameByHandle(handle, &stored[0], uint32(len(stored)), 0)
	if err != nil || count >= uint32(len(stored)) || filepath.Base(windows.UTF16ToString(stored[:])) != name {
		return fmt.Errorf("installation name differs from its stored spelling: %q", name)
	}
	return nil
}

func namesIn(handle windows.Handle, limit int) ([]string, error) {
	process := windows.CurrentProcess()
	var clone windows.Handle
	if err := windows.DuplicateHandle(process, handle, process, &clone, 0, false, windows.DUPLICATE_SAME_ACCESS); err != nil {
		return nil, err
	}
	folder := os.NewFile(uintptr(clone), "installation")
	defer folder.Close()
	names, err := folder.Readdirnames(limit + 1)
	if err != nil && !errors.Is(err, io.EOF) {
		return nil, err
	}
	if len(names) > limit {
		return nil, fmt.Errorf("installation directory contains too many entries")
	}
	sort.Strings(names)
	return names, nil
}

func newOwnedFile(parent windows.Handle, name string) (stagedEntry, error) {
	handle, err := openRelative(parent, name, windows.FILE_GENERIC_WRITE|windows.DELETE,
		windows.FILE_CREATE, windows.FILE_NON_DIRECTORY_FILE, nil)
	if err != nil {
		return stagedEntry{}, err
	}
	return stagedEntry{handle: handle, file: os.NewFile(uintptr(handle), name)}, nil
}

func writeSynced(file *os.File, data []byte) error {
	if _, err := file.Write(data); err != nil {
		return err
	}
	return file.Sync()
}

func readOwned(parent windows.Handle, name string, limit int64) (data []byte, err error) {
	entry, err := exactEntry(parent, name, false, false)
	if err != nil {
		return nil, err
	}
	defer entry.file.Close()
	data, err = io.ReadAll(io.LimitReader(entry.file, limit+1))
	if err != nil {
		return nil, err
	}
	if int64(len(data)) > limit {
		return nil, fmt.Errorf("installation file exceeds its limit: %q", name)
	}
	return data, nil
}

func ownedBytes(name string, data []byte) ownedEntry {
	return ownedEntry{Name: name, Size: int64(len(data)), SHA256: fmt.Sprintf("%x", sha256.Sum256(data))}
}

func atomicFile(parent, destination windows.Handle, name string, data []byte, replace bool) (err error) {
	scratch := ".gridgrind-stage-" + rand.Text()
	entry, err := newOwnedFile(parent, scratch)
	if err != nil {
		return err
	}
	remove := true
	defer func() { err = errors.Join(err, closeStage([]stagedEntry{entry}, remove)) }()
	if err := writeSynced(entry.file, data); err != nil {
		return err
	}
	// A rename whose result is uncertain must not be followed by deleting its source handle.
	remove = false
	err = publish(entry.handle, destination, name, replace)
	if errors.Is(err, windows.STATUS_OBJECT_NAME_COLLISION) {
		remove = true
	}
	if err != nil {
		return fmt.Errorf("publishing %q from %q: %w", name, scratch, err)
	}
	return nil
}

func verifyBytes(file *os.File, expected ownedEntry) error {
	hash := sha256.New()
	size, err := io.Copy(hash, io.LimitReader(file, expected.Size+1))
	if err != nil {
		return err
	}
	if size != expected.Size || fmt.Sprintf("%x", hash.Sum(nil)) != expected.SHA256 {
		return fmt.Errorf("installed bytes changed: %q", expected.Name)
	}
	return nil
}

func orderedEntries(records []ownedEntry) ([]ownedEntry, error) {
	sorted := append([]ownedEntry(nil), records...)
	sort.Slice(sorted, func(i, j int) bool { return sorted[i].Name < sorted[j].Name })
	if len(sorted) == 0 || len(sorted) > maxOwned {
		return nil, fmt.Errorf("installation inventory is outside its entry limit")
	}
	known := make(map[string]bool, len(sorted))
	folded := make(map[string]bool, len(sorted))
	for _, record := range sorted {
		// The managed root adds components outside the bounded package ZIP name.
		parts := strings.Split(record.Name, "/")
		if len(record.Name) > maxName+64 || len(parts) > 36 {
			return nil, fmt.Errorf("installation inventory path is too long")
		}
		for _, part := range parts {
			if _, err := memberName("inventory/"+part, "inventory", false); err != nil {
				return nil, err
			}
		}
		if record.Directory && (record.Size != 0 || record.SHA256 != "") ||
			!record.Directory && (record.Size < 0 || record.Size > maxArchive || !digestPattern.MatchString(record.SHA256)) {
			return nil, fmt.Errorf("invalid installation entry %q", record.Name)
		}
		parent := path.Dir(record.Name)
		if parent != "." && !known[parent] {
			return nil, fmt.Errorf("installation inventory is missing parent of %q", record.Name)
		}
		key := strings.ToUpper(record.Name)
		if folded[key] {
			return nil, fmt.Errorf("duplicate installation entry %q", record.Name)
		}
		known[record.Name] = record.Directory
		folded[key] = true
	}
	return sorted, nil
}

func bindOwned(parent windows.Handle, records []ownedEntry, remove, resume bool) (result []stagedEntry, err error) {
	records, err = orderedEntries(records)
	if err != nil {
		return nil, err
	}
	children := make(map[string]map[string]bool)
	for _, entry := range records {
		directory := path.Dir(entry.Name)
		if children[directory] == nil {
			children[directory] = make(map[string]bool)
		}
		children[directory][path.Base(entry.Name)] = true
	}
	directories := map[string]windows.Handle{".": parent}
	var opened []stagedEntry
	defer func() {
		if err != nil {
			err = errors.Join(err, closeStage(opened, false))
		}
	}()
	for _, entry := range records {
		directory, present := directories[path.Dir(entry.Name)]
		if !present && resume {
			continue
		}
		bound, err := exactEntry(directory, path.Base(entry.Name), entry.Directory, remove)
		if resume && missing(err) {
			continue
		}
		if err != nil {
			return nil, err
		}
		opened = append(opened, bound)
		if entry.Key != (directoryKey{}) {
			key, err := filesystemKey(bound.handle)
			if err != nil || key != entry.Key {
				return nil, fmt.Errorf("installed object was replaced: %q", entry.Name)
			}
		}
		if entry.Directory {
			directories[entry.Name] = bound.handle
			expected := children[entry.Name]
			names, err := namesIn(bound.handle, len(expected))
			if err != nil {
				return nil, err
			}
			for _, name := range names {
				if !expected[name] {
					return nil, fmt.Errorf("unowned installation entry %q", path.Join(entry.Name, name))
				}
			}
		} else if err := verifyBytes(bound.file, entry); err != nil {
			return nil, err
		}
	}
	return opened, nil
}

func pinRemovalEntries(entries []ownedEntry, opened []stagedEntry) ([]ownedEntry, error) {
	entries, err := orderedEntries(entries)
	if err != nil {
		return nil, err
	}
	if len(entries) != len(opened) {
		return nil, fmt.Errorf("removal inventory changed before journaling")
	}
	for index := range entries {
		key, err := filesystemKey(opened[index].handle)
		if err != nil {
			return nil, err
		}
		entries[index].Key = key
	}
	return entries, nil
}

func prefixEntries(prefix string, entries []ownedEntry) []ownedEntry {
	var result []ownedEntry
	for _, entry := range entries {
		entry.Name = strings.TrimSuffix(prefix, "/") + "/" + entry.Name
		result = append(result, entry)
	}
	return result
}
