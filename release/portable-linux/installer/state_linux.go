package main

import (
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"maps"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"golang.org/x/sys/unix"
)

const (
	ownershipRoot  = ".gridgrind-install"
	removalJournal = ".gridgrind-install-removal"
	mutationLock   = ".gridgrind-install.lock"
	stagePrefix    = ".gridgrind-stage-"
	commandName    = "gridgrind"
	generations    = ownershipRoot + "/generations"
	ownerFile      = ownershipRoot + "/owner"
	maxJournal     = 64 << 20
	maxGenerations = 128
)

type installation struct {
	bin   string
	mount uint64
}

type owner struct {
	Schema string `json:"schema"`
	Bin    string `json:"bin"`
}

type ownedGeneration struct {
	Owner   owner           `json:"owner"`
	Package packageIdentity `json:"package"`
}

type inventory struct {
	Owner    owner            `json:"owner"`
	Selector string           `json:"selector,omitempty"`
	Entries  map[string]entry `json:"entries"`
}

type journal struct {
	Inventory inventory `json:"inventory"`
	SHA256    string    `json:"sha256"`
}

func (i installation) owner() owner { return owner{Schema: packageSchema, Bin: i.bin} }

func readMetadata(path string, limit int64) ([]byte, error) {
	file, err := openOrdinary(path)
	if err != nil {
		return nil, err
	}
	defer file.Close()
	data, err := io.ReadAll(io.LimitReader(file, limit+1))
	if err == nil && int64(len(data)) > limit {
		err = fmt.Errorf("metadata exceeds its size limit at %q", path)
	}
	return data, err
}

func readCanonical(path string, limit int64, record any) error {
	data, err := readMetadata(path, limit)
	if err != nil {
		return err
	}
	if err := json.Unmarshal(data, record); err != nil {
		return err
	}
	expected, err := json.Marshal(record)
	if err != nil {
		return err
	}
	if !bytes.Equal(data, expected) {
		return fmt.Errorf("invalid canonical metadata at %q", path)
	}
	return nil
}

func writeCanonical(path string, record any) error {
	data, err := json.Marshal(record)
	if err != nil {
		return err
	}
	if len(data) > maxJournal {
		return fmt.Errorf("ownership metadata exceeds its size limit")
	}
	root, err := os.OpenRoot(filepath.Dir(path))
	if err != nil {
		return err
	}
	defer root.Close()
	return writeMember(root, bytes.NewReader(data), filepath.Base(path), false, 0600)
}

func digestInventory(value inventory) (string, error) {
	data, err := json.Marshal(value)
	if err != nil {
		return "", err
	}
	return fmt.Sprintf("%x", sha256.Sum256(data)), nil
}

func measure(path string, mount uint64, expected entry) (entry, error) {
	var file *os.File
	var err error
	if expected.Directory {
		var fd int
		fd, err = unix.Open(path, directoryFlags, 0)
		if err == nil {
			file = os.NewFile(uintptr(fd), path)
		}
	} else {
		file, err = openOrdinary(path)
	}
	if err != nil {
		return entry{}, err
	}
	defer file.Close()
	fd := int(file.Fd())
	var info unix.Stat_t
	if err := unix.Fstat(fd, &info); err != nil {
		return entry{}, err
	}
	directory := info.Mode&unix.S_IFMT == unix.S_IFDIR
	regular := info.Mode&unix.S_IFMT == unix.S_IFREG
	if info.Uid != uint32(os.Getuid()) || (!directory && (!regular || info.Nlink != 1)) ||
		directory != expected.Directory || info.Mode&07777 != expected.Mode {
		return entry{}, fmt.Errorf("unexpected owner, link count, type or mode")
	}
	id, err := mountID(fd)
	if err != nil || id != mount {
		return entry{}, fmt.Errorf("unexpected mount")
	}
	if directory {
		return expected, checkDirectory(fd, true, false)
	}
	if err := rejectACL(fd, false, false); err != nil {
		return entry{}, err
	}
	if info.Size < 0 || info.Size > maxArchive || (expected.SHA256 != "" && info.Size != expected.Bytes) {
		return entry{}, fmt.Errorf("unexpected file size")
	}
	hash := sha256.New()
	n, err := io.Copy(hash, io.LimitReader(file, info.Size+1))
	if err != nil {
		return entry{}, err
	}
	if n != info.Size {
		return entry{}, fmt.Errorf("file size changed")
	}
	return entry{Mode: expected.Mode, Bytes: n, SHA256: hex.EncodeToString(hash.Sum(nil))}, nil
}

// Validate every present entry before allowing removal. A previously interrupted
// removal may have erased earlier entries, leaving the same journal active.
func verifyTree(root string, mount uint64, expected map[string]entry, partial bool) ([]string, error) {
	var present []string
	err := filepath.WalkDir(root, func(path string, child fs.DirEntry, err error) error {
		if errors.Is(err, os.ErrNotExist) && path == root && partial {
			return nil
		}
		if err != nil {
			return err
		}
		name, err := filepath.Rel(root, path)
		if err != nil {
			return err
		}
		wanted, ok := expected[name]
		if !ok {
			return fmt.Errorf("unexpected installation entry %q", path)
		}
		got, err := measure(path, mount, wanted)
		if err != nil {
			return fmt.Errorf("%s: %w", path, err)
		}
		if got != wanted {
			return fmt.Errorf("installation bytes differ at %q", path)
		}
		present = append(present, name)
		return nil
	})
	if err != nil {
		return nil, err
	}
	if !partial && len(present) != len(expected) {
		return nil, fmt.Errorf("installation files are missing")
	}
	return present, nil
}

func (i installation) managedNames() error {
	children, err := os.ReadDir(i.bin)
	if err != nil {
		return err
	}
	for _, child := range children {
		name := child.Name()
		lower := strings.ToLower(name)
		if lower != name && (lower == commandName || reserved(lower)) {
			return fmt.Errorf("conflicting GridGrind entry %q", name)
		}
	}
	return nil
}

func (i installation) selector() (string, error) {
	path := filepath.Join(i.bin, commandName)
	var info unix.Stat_t
	err := unix.Lstat(path, &info)
	if errors.Is(err, os.ErrNotExist) {
		return "", nil
	}
	if err != nil {
		return "", err
	}
	if info.Mode&unix.S_IFMT != unix.S_IFLNK || info.Uid != uint32(os.Getuid()) {
		return "", fmt.Errorf("public command path is occupied")
	}
	return os.Readlink(path)
}

func generationName(p packageIdentity) string { return p.Version + "-" + p.ArchiveSHA256 }

func (i installation) state() (inventory, map[string]packageIdentity, error) {
	current := inventory{Owner: i.owner()}
	versions := make(map[string]packageIdentity)
	selector, err := i.selector()
	if err != nil {
		return current, nil, err
	}
	current.Selector = selector
	root := filepath.Join(i.bin, ownershipRoot)
	if _, err := measure(root, i.mount, entry{Directory: true, Mode: 0700}); errors.Is(err, os.ErrNotExist) {
		if selector != "" {
			return current, nil, fmt.Errorf("public command exists without its installation root")
		}
		return current, versions, nil
	} else if err != nil {
		return current, nil, err
	}
	ownerPath := filepath.Join(i.bin, ownerFile)
	ownerEntry, err := measure(ownerPath, i.mount, entry{Mode: 0600})
	if err != nil {
		return current, nil, err
	}
	var saved owner
	if err := readCanonical(ownerPath, 4096, &saved); err != nil {
		return current, nil, err
	}
	if saved != current.Owner {
		return current, nil, fmt.Errorf("installation belongs to a different directory")
	}
	gens := filepath.Join(i.bin, generations)
	if _, err := measure(gens, i.mount, entry{Directory: true, Mode: 0700}); err != nil {
		return current, nil, err
	}
	dirs, err := os.ReadDir(gens)
	if err != nil {
		return current, nil, err
	}
	if len(dirs) == 0 || len(dirs) > maxGenerations {
		return current, nil, fmt.Errorf("invalid generation count")
	}

	current.Entries = map[string]entry{".": {Directory: true, Mode: 0700}, "generations": {Directory: true, Mode: 0700},
		"owner": ownerEntry}
	for _, dir := range dirs {
		name := dir.Name()
		gen := filepath.Join(gens, name)
		rootEntry := entry{Directory: true, Mode: 0755}
		if _, err := measure(gen, i.mount, rootEntry); err != nil {
			return current, nil, err
		}
		receiptPath := filepath.Join(gen, "receipt")
		receiptEntry, err := measure(receiptPath, i.mount, entry{Mode: 0600})
		if err != nil {
			return current, nil, err
		}
		var receipt ownedGeneration
		if err := readCanonical(receiptPath, 4096, &receipt); err != nil {
			return current, nil, err
		}
		if receipt.Owner != current.Owner || !receipt.Package.valid() || name != generationName(receipt.Package) {
			return current, nil, fmt.Errorf("invalid generation receipt at %q", gen)
		}
		if _, duplicate := versions[receipt.Package.Version]; duplicate {
			return current, nil, fmt.Errorf("different generations already own the same version")
		}
		entries, err := readManifest(gen, receipt.Package)
		if err != nil {
			return current, nil, err
		}
		entries["receipt"], entries["."] = receiptEntry, rootEntry
		prefix := filepath.Join("generations", name)
		for path, entry := range entries {
			current.Entries[filepath.Join(prefix, path)] = entry
		}
		versions[receipt.Package.Version] = receipt.Package
	}
	if selector != "" && !current.ownsSelector() {
		return current, nil, fmt.Errorf("public command selects an unverified generation")
	}
	_, err = verifyTree(root, i.mount, current.Entries, false)
	return current, versions, err
}

func (v inventory) ownsSelector() bool {
	prefix := ownershipRoot + "/generations/"
	if !strings.HasPrefix(v.Selector, prefix) || !strings.HasSuffix(v.Selector, "/bin/gridgrind") {
		return false
	}
	name := strings.TrimSuffix(strings.TrimPrefix(v.Selector, prefix), "/bin/gridgrind")
	item, exists := v.Entries[strings.TrimPrefix(v.Selector, ownershipRoot+"/")]
	return archivePart(name) && exists && !item.Directory && item.Mode == 0755
}

func (i installation) remove(ctx context.Context, scratch string) error {
	path := filepath.Join(i.bin, removalJournal)
	if _, err := os.Lstat(path); errors.Is(err, os.ErrNotExist) {
		current, _, err := i.state()
		if err != nil || len(current.Entries) == 0 {
			return err
		}
		sum, err := digestInventory(current)
		if err != nil {
			return err
		}
		staged := filepath.Join(scratch, "removal")
		if err := writeCanonical(staged, journal{Inventory: current, SHA256: sum}); err != nil {
			return err
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		if err := renameAbsent(staged, path); err != nil {
			return err
		}
	} else if err != nil {
		return err
	}
	journalEntry, err := measure(path, i.mount, entry{Mode: 0600})
	if err != nil {
		return err
	}
	var saved journal
	if err := readCanonical(path, maxJournal, &saved); err != nil {
		return err
	}
	expected := saved.Inventory
	sum, err := digestInventory(expected)
	if err != nil || sum != saved.SHA256 || expected.Owner != i.owner() ||
		expected.Entries["."] != (entry{Directory: true, Mode: 0700}) ||
		(expected.Selector != "" && !expected.ownsSelector()) {
		return fmt.Errorf("invalid removal journal")
	}
	for name := range maps.Keys(expected.Entries) {
		if name != "." && !validInventoryPath(name) {
			return fmt.Errorf("invalid path in removal journal")
		}
	}
	root := filepath.Join(i.bin, ownershipRoot)
	present, err := verifyTree(root, i.mount, expected.Entries, true)
	if err != nil {
		return err
	}
	selector, err := i.selector()
	if err != nil {
		return err
	}
	if selector != "" {
		if selector != expected.Selector || len(present) == 0 {
			return fmt.Errorf("public command differs from the removal journal")
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		if err := os.Remove(filepath.Join(i.bin, commandName)); err != nil {
			return err
		}
	}
	slices.Reverse(present)
	for _, name := range present {
		if err := ctx.Err(); err != nil {
			return err
		}
		if err := os.Remove(filepath.Join(root, name)); err != nil {
			return err
		}
	}
	for _, name := range []string{ownershipRoot, commandName} {
		if _, err := os.Lstat(filepath.Join(i.bin, name)); !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("removal path still exists or cannot be verified absent: %s", name)
		}
	}
	if actual, err := measure(path, i.mount, journalEntry); err != nil {
		return err
	} else if actual != journalEntry {
		return fmt.Errorf("removal journal changed before retirement")
	}
	return os.Remove(path)
}
