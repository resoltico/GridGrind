package main

import (
	"crypto/rand"
	"errors"
	"fmt"
	"os"
	"path/filepath"
)

const bootstrapPrefix = ".gridgrind-bootstrap-"

// Publish the first record before exposing any scratch at its managed path.
// The temporary workspace is a sibling so the first publication cannot leave
// unrecorded entries in the data root, even if the process is killed.
func (l locations) recordBootstrap(s *state) (result error) {
	s.BootstrapTemp = bootstrapPrefix + rand.Text()
	parent := filepath.Dir(l.data)
	staged := filepath.Join(parent, s.BootstrapTemp)
	created, err := createInstallDirectory(staged)
	if err != nil {
		return fmt.Errorf("prepare GridGrind bootstrap beside the data directory in %q: %w", parent, err)
	}
	if !created {
		return refuseScratch(staged)
	}
	var committed bool
	work := filepath.Join(staged, transactionWorkName)
	defer func() {
		if committed {
			return
		}
		if s.TransactionWorkID != "" {
			result = errors.Join(result, removeOwned(work, s.TransactionWorkID))
		}
		if s.ScratchID != "" {
			result = errors.Join(result, removeOwned(staged, s.ScratchID))
		}
	}()
	s.ScratchID, err = fileIdentity(staged)
	if err != nil {
		return err
	}
	created, err = createInstallDirectory(work)
	if err != nil {
		return err
	}
	if !created {
		return refuseScratch(work)
	}
	s.TransactionWorkID, err = fileIdentity(work)
	if err != nil {
		return err
	}
	if err := l.writeState(s, work, false); err != nil {
		return fmt.Errorf("publish first installation record from %q on the same filesystem as %q: %w", parent, l.data, err)
	}
	committed = true
	return nil
}

// The no-replace rename has two recoverable sides. In either location the
// complete workspace must have the identities in the committed first record.
func (l locations) finishBootstrap(s *state) error {
	if s.BootstrapTemp == "" {
		return nil
	}
	entries, err := os.ReadDir(l.data)
	if err != nil {
		return err
	}
	for _, entry := range entries {
		name := entry.Name()
		if name != stateName && name != scratchName && !(l.privateBin() && name == "bin" && entry.IsDir()) {
			return fmt.Errorf("unexpected entry during GridGrind bootstrap: %q", name)
		}
	}
	if s.PrivateBinID != "" {
		if err := verifyInstallDirectory(l.bin, s.PrivateBinID); err != nil {
			return err
		}
	}
	staged := filepath.Join(filepath.Dir(l.data), s.BootstrapTemp)
	path := l.scratch()
	if _, err := os.Lstat(path); errors.Is(err, os.ErrNotExist) {
		path = staged
	} else if err != nil {
		return err
	}
	if err := prepareDirectory(path, false); err != nil {
		return err
	}
	if err := verifyScratchIdentity(path, s.ScratchID); err != nil {
		return err
	}
	entries, err = os.ReadDir(path)
	if err != nil {
		return err
	}
	if len(entries) != 1 || entries[0].Name() != transactionWorkName {
		return refuseScratch(path)
	}
	work := filepath.Join(path, transactionWorkName)
	if err := prepareDirectory(work, false); err != nil {
		return err
	}
	if err := verifyScratchIdentity(work, s.TransactionWorkID); err != nil {
		return err
	}
	// A crash while clearing BootstrapTemp can strand another record write.
	// Verify it with the ordinary transaction rules after the scratch rename.
	if path == staged {
		children, err := os.ReadDir(work)
		if err != nil {
			return err
		}
		if len(children) != 0 {
			return refuseScratch(work)
		}
		if err := publishPath(staged, l.scratch(), false); err != nil {
			return err
		}
	}
	if err := l.recoverTransactionWork(s); err != nil {
		return err
	}
	s.BootstrapTemp = ""
	return l.save(s)
}
