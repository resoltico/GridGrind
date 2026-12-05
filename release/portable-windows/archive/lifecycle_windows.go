package main

import (
	"archive/zip"
	"bytes"
	"crypto/rand"
	"crypto/sha256"
	"errors"
	"fmt"
	"path/filepath"
	"strings"

	"golang.org/x/sys/windows"
	"gridgrind/windows-archive/internal/installlayout"
)

const maxGenerations = 16
const maxLauncher = 32 << 20

type installSnapshot struct {
	Owner        ownerRecord
	Generations  map[string]generationReceipt
	Entries      []ownedEntry
	Selector     string
	Launcher     bool
	LauncherZone zoneFact
}

type removalPlan struct {
	Owner   ownerRecord
	Entries []ownedEntry
}

type removalJournal struct {
	Plan   removalPlan
	SHA256 string
}

func readSnapshot(parent windows.Handle, key directoryKey, sid *windows.SID) (installSnapshot, error) {
	state, err := exactEntry(parent, installlayout.State, true, false)
	if missing(err) {
		launcher, launcherErr := exactEntry(parent, installlayout.Launcher, false, false)
		if launcherErr == nil {
			launcher.file.Close()
		}
		if !missing(launcherErr) {
			return installSnapshot{}, fmt.Errorf("a command exists without a verified GridGrind installation")
		}
		return installSnapshot{}, nil
	}
	if err != nil {
		return installSnapshot{}, err
	}
	defer windows.CloseHandle(state.handle)
	if err := requirePrivate(state.handle, sid); err != nil {
		return installSnapshot{}, err
	}
	ownerBytes, err := readOwned(state.handle, installlayout.Owner, maxRecord)
	if err != nil {
		return installSnapshot{}, err
	}
	snapshot := installSnapshot{Generations: make(map[string]generationReceipt)}
	if err := decodeRecord(ownerBytes, &snapshot.Owner); err != nil {
		return installSnapshot{}, err
	}
	if snapshot.Owner.Schema != 1 || snapshot.Owner.Parent != key ||
		(identity{Target: snapshot.Owner.Target}).machine() == 0 {
		return installSnapshot{}, fmt.Errorf("installation owner or format differs")
	}
	statePath := installlayout.State
	generationsPath := statePath + "/" + installlayout.Generations
	snapshot.Entries = []ownedEntry{{Name: statePath, Directory: true}, {Name: generationsPath, Directory: true},
		ownedBytes(statePath+"/"+installlayout.Owner, ownerBytes)}
	generations, err := exactEntry(state.handle, installlayout.Generations, true, false)
	if err != nil {
		return installSnapshot{}, err
	}
	defer windows.CloseHandle(generations.handle)
	names, err := namesIn(generations.handle, maxGenerations)
	if err != nil {
		return installSnapshot{}, err
	}
	for _, name := range names {
		generation, err := exactEntry(generations.handle, name, true, false)
		if err != nil {
			return installSnapshot{}, err
		}
		receiptBytes, err := readOwned(generation.handle, installlayout.Receipt, maxRecord)
		windows.CloseHandle(generation.handle)
		if err != nil {
			return installSnapshot{}, err
		}
		var receipt generationReceipt
		if err := decodeRecord(receiptBytes, &receipt); err != nil {
			return installSnapshot{}, err
		}
		if !receipt.Package.valid() || !receipt.Zone.valid() || receipt.Package.Target != snapshot.Owner.Target ||
			name != installlayout.Generation(receipt.Package.Version) {
			return installSnapshot{}, fmt.Errorf("installation generation does not match its receipt: %q", name)
		}
		prefix := generationsPath + "/" + name
		snapshot.Generations[name] = receipt
		snapshot.Entries = append(snapshot.Entries, ownedEntry{Name: prefix, Directory: true},
			ownedBytes(prefix+"/"+installlayout.Receipt, receiptBytes))
		entries := prefixEntries(prefix, receipt.Entries)
		for i := range entries {
			if entries[i].Zone != (zoneFact{}) {
				return installSnapshot{}, fmt.Errorf("installation entry duplicates generation zone evidence: %q", entries[i].Name)
			}
			if !entries[i].Directory {
				entries[i].Zone = receipt.Zone
			}
		}
		snapshot.Entries = append(snapshot.Entries, entries...)
	}
	selector, err := readOwned(state.handle, installlayout.Active, 128)
	if err == nil {
		snapshot.Selector = strings.TrimSuffix(string(selector), "\n")
		if _, ok := snapshot.Generations[snapshot.Selector]; !ok || string(selector) != snapshot.Selector+"\n" {
			return installSnapshot{}, fmt.Errorf("activation record names an unowned generation")
		}
		snapshot.Entries = append(snapshot.Entries, ownedBytes(statePath+"/"+installlayout.Active, selector))
	} else if !missing(err) {
		return installSnapshot{}, err
	}
	launcher, zone, err := readLauncher(parent)
	if err == nil {
		measured := ownedBytes(installlayout.Launcher, launcher)
		measured.Zone = zoneEvidence(zone)
		if !knownLauncher(snapshot.Generations, measured) {
			return installSnapshot{}, fmt.Errorf("the public GridGrind command differs from every owned launcher")
		}
		snapshot.Launcher = true
		snapshot.LauncherZone = measured.Zone
		snapshot.Entries = append(snapshot.Entries, measured)
	} else if !missing(err) {
		return installSnapshot{}, err
	}
	verified, err := bindOwned(parent, snapshot.Entries, false, false)
	if err != nil {
		return installSnapshot{}, err
	}
	return snapshot, closeStage(verified, false)
}

func knownLauncher(generations map[string]generationReceipt, launcher ownedEntry) bool {
	for _, receipt := range generations {
		for _, entry := range receipt.Entries {
			if entry.Name == "bin/"+installlayout.Launcher && !entry.Directory &&
				entry.Size == launcher.Size && entry.SHA256 == launcher.SHA256 && receipt.Zone == launcher.Zone {
				return true
			}
		}
	}
	return false
}

func initializeState(parent windows.Handle, owner ownerRecord, acl *windows.SECURITY_DESCRIPTOR) (err error) {
	scratch := ".gridgrind-stage-" + rand.Text()
	stage, err := openRelative(parent, scratch, directoryAccess|windows.DELETE, windows.FILE_CREATE, windows.FILE_DIRECTORY_FILE, acl)
	if err != nil {
		return err
	}
	entries := []stagedEntry{{handle: stage}}
	remove := true
	defer func() { err = errors.Join(err, closeStage(entries, remove)) }()
	generations, err := openRelative(stage, installlayout.Generations, windows.DELETE,
		windows.FILE_CREATE, windows.FILE_DIRECTORY_FILE, nil)
	if err != nil {
		return err
	}
	entries = append(entries, stagedEntry{handle: generations})
	record, err := newOwnedFile(stage, installlayout.Owner)
	if err != nil {
		return err
	}
	entries = append(entries, record)
	data, err := encodeRecord(owner)
	if err != nil {
		return err
	}
	if err := writeSynced(record.file, data); err != nil {
		return err
	}
	closeErr := closeStage(entries[1:], false)
	entries = entries[:1]
	remove = false
	if closeErr != nil {
		return closeErr
	}
	return publish(stage, parent, installlayout.State, false)
}

func installPackage(directory string, pins identity, archive *zip.Reader) (string, error) {
	return installPackageWithProvenance(directory, pins, archive, nil)
}

func installPackageWithProvenance(directory string, pins identity, archive *zip.Reader, zone []byte) (string, error) {
	mark := zoneEvidence(zone)
	if !mark.valid() {
		return "", fmt.Errorf("invalid NTFS zone data stream")
	}
	var process, native uint16
	if err := windows.IsWow64Process2(windows.CurrentProcess(), &process, &native); err != nil || process != 0 || native != pins.machine() {
		return "", fmt.Errorf("the installer must run on its matching native Windows architecture")
	}
	if directory == "" {
		var err error
		directory, err = defaultInstallParent(true)
		if err != nil {
			return "", err
		}
	}
	err := withParent(directory, func(parent windows.Handle, key directoryKey, sid *windows.SID, acl *windows.SECURITY_DESCRIPTOR) error {
		if _, err := readOwned(parent, installlayout.Removal, maxRecord); !missing(err) {
			return fmt.Errorf("finish the interrupted GridGrind uninstall before installing")
		}
		snapshot, err := readSnapshot(parent, key, sid)
		if err != nil {
			return err
		}
		owner := ownerRecord{Schema: 1, Parent: key, Target: pins.Target}
		if snapshot.Entries == nil {
			if err := initializeState(parent, owner, acl); err != nil {
				return err
			}
		} else if snapshot.Owner != owner {
			return fmt.Errorf("the installed Windows target differs from the package")
		}
		name := installlayout.Generation(pins.Version)
		existing, found := snapshot.Generations[name]
		if found && existing.Package != pins {
			return fmt.Errorf("different bytes already own Windows version %q", pins.Version)
		}
		if found && existing.Zone != mark {
			return fmt.Errorf("Windows version %q is already bound to different zone provenance", pins.Version)
		}
		if snapshot.Launcher && snapshot.LauncherZone != mark {
			return fmt.Errorf("the existing public launcher has different zone provenance")
		}
		if snapshot.Selector == name && snapshot.Launcher {
			return nil
		}
		state, err := exactEntry(parent, installlayout.State, true, false)
		if err != nil {
			return err
		}
		defer windows.CloseHandle(state.handle)
		generations, err := exactEntry(state.handle, installlayout.Generations, true, false)
		if err != nil {
			return err
		}
		defer windows.CloseHandle(generations.handle)
		if !found {
			if len(snapshot.Generations) >= maxGenerations || len(snapshot.Entries)+len(archive.File)+6 > maxOwned {
				return fmt.Errorf("installation inventory limit reached")
			}
			if err := stageGeneration(parent, generations.handle, acl, pins, archive, zone); err != nil {
				return err
			}
		}
		if !snapshot.Launcher {
			if err := installDispatcher(parent, generations.handle, name, zone); err != nil {
				return err
			}
		}
		return atomicFile(parent, state.handle, installlayout.Active, []byte(name+"\n"), snapshot.Selector != "")
	})
	if err != nil {
		return "", err
	}
	return filepath.Join(directory, installlayout.Launcher), nil
}

func installDispatcher(parent, generations windows.Handle, name string, zone []byte) error {
	generation, err := exactEntry(generations, name, true, false)
	if err != nil {
		return err
	}
	defer windows.CloseHandle(generation.handle)
	bin, err := exactEntry(generation.handle, "bin", true, false)
	if err != nil {
		return err
	}
	defer windows.CloseHandle(bin.handle)
	data, originalZone, err := readLauncher(bin.handle)
	if err != nil {
		return err
	}
	if !bytes.Equal(originalZone, zone) {
		return fmt.Errorf("staged dispatcher zone provenance changed")
	}
	return atomicMarkedFile(parent, parent, installlayout.Launcher, data, originalZone, false)
}

func readLauncher(parent windows.Handle) ([]byte, []byte, error) {
	name := installlayout.Launcher
	entry, err := exactEntry(parent, name, false, false)
	if err != nil {
		return nil, nil, err
	}
	defer entry.file.Close()
	data, err := readEntry(entry.file, name, maxLauncher)
	if err != nil {
		return nil, nil, err
	}
	zone, held, err := readZone(entry.handle, name, windows.FILE_SHARE_READ)
	if held != nil {
		err = errors.Join(err, held.Close())
	}
	return data, zone, err
}

func removalBytes(plan removalPlan) ([]byte, error) {
	canonical, err := encodeRecord(plan)
	if err != nil {
		return nil, err
	}
	return encodeRecord(removalJournal{Plan: plan, SHA256: fmt.Sprintf("%x", sha256.Sum256(canonical))})
}

func readRemoval(data []byte, key directoryKey) (removalPlan, error) {
	var journal removalJournal
	if err := decodeRecord(data, &journal); err != nil {
		return removalPlan{}, err
	}
	canonical, err := removalBytes(journal.Plan)
	if err != nil || (identity{Target: journal.Plan.Owner.Target}).machine() == 0 ||
		journal.Plan.Owner.Schema != 1 || journal.Plan.Owner.Parent != key || string(canonical) != string(data) {
		return removalPlan{}, fmt.Errorf("the removal journal no longer matches this installation")
	}
	var state, generations bool
	for _, entry := range journal.Plan.Entries {
		if entry.Key == (directoryKey{}) {
			return removalPlan{}, fmt.Errorf("removal journal lacks a retained file identity")
		}
		switch {
		case entry.Name == installlayout.State && entry.Directory:
			state = true
		case entry.Name == installlayout.State+"/"+installlayout.Generations && entry.Directory:
			generations = true
		case entry.Name == installlayout.Launcher && !entry.Directory:
		case strings.HasPrefix(entry.Name, installlayout.State+"/"):
		default:
			return removalPlan{}, fmt.Errorf("removal journal names an entry outside the installation")
		}
	}
	if !state || !generations {
		return removalPlan{}, fmt.Errorf("removal journal lacks the managed installation directories")
	}
	return journal.Plan, nil
}

func uninstallPackage(directory string) error {
	if directory == "" {
		var err error
		directory, err = defaultInstallParent(false)
		if err != nil || directory == "" {
			return err
		}
	}
	return withParent(directory, func(parent windows.Handle, key directoryKey, sid *windows.SID, _ *windows.SECURITY_DESCRIPTOR) error {
		data, err := readOwned(parent, installlayout.Removal, maxRecord)
		resume := err == nil
		var plan removalPlan
		if resume {
			plan, err = readRemoval(data, key)
		} else if missing(err) {
			var snapshot installSnapshot
			snapshot, err = readSnapshot(parent, key, sid)
			if err == nil && snapshot.Entries == nil {
				return nil
			}
			plan = removalPlan{snapshot.Owner, snapshot.Entries}
		}
		if err != nil {
			return err
		}
		bound, err := bindOwned(parent, plan.Entries, true, resume)
		if err != nil {
			return err
		}
		if !resume {
			plan.Entries, err = pinRemovalEntries(plan.Entries, bound)
			if err == nil {
				data, err = removalBytes(plan)
			}
			if err == nil {
				err = atomicFile(parent, parent, installlayout.Removal, data, false)
			}
			if err != nil {
				return errors.Join(err, closeStage(bound, false))
			}
		}
		for index := len(bound) - 1; index >= 0; index-- {
			if err := closeStage(bound[index:index+1], true); err != nil {
				return errors.Join(fmt.Errorf("uninstall interrupted, run uninstall again after resolving the refusal: %w", err),
					closeStage(bound[:index], false))
			}
		}
		for _, entry := range []struct {
			name      string
			directory bool
		}{{installlayout.State, true}, {installlayout.Launcher, false}} {
			remaining, err := exactEntry(parent, entry.name, entry.directory, false)
			if err == nil {
				closeStage([]stagedEntry{remaining}, false)
			}
			if !missing(err) {
				return fmt.Errorf("uninstall could not establish that %q was removed", entry.name)
			}
		}
		journal, err := exactEntry(parent, installlayout.Removal, false, true)
		if err != nil {
			return err
		}
		if err := requireOrdinaryStreams(journal.handle, installlayout.Removal, false); err != nil {
			return errors.Join(err, closeStage([]stagedEntry{journal}, false))
		}
		return closeStage([]stagedEntry{journal}, true)
	})
}
