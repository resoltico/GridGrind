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
// Both candidate locations keep uncommitted bootstrap work out of the scratch
// namespace. Only the location in the committed record can be resumed.
func (l locations) recordBootstrap(s *state) error {
	retry, parentErr := l.recordBootstrapAt(s, false)
	if !retry {
		return parentErr
	}
	if _, binErr := l.recordBootstrapAt(s, true); binErr != nil {
		return fmt.Errorf("cannot prepare the first GridGrind installation record. Choose a writable child directory on the desired volume as --data-dir, with a writable data parent on that volume: %w",
			errors.Join(parentErr, binErr))
	}
	return nil
}

func (l locations) bootstrapPath(s *state) string {
	if s.BootstrapInBin {
		return filepath.Join(l.bin, s.BootstrapTemp)
	}
	return filepath.Join(filepath.Dir(l.data), s.BootstrapTemp)
}

func (l locations) recordBootstrapAt(s *state, inBin bool) (retry bool, result error) {
	s.BootstrapTemp = bootstrapPrefix + rand.Text()
	s.BootstrapInBin = inBin
	s.ScratchID, s.TransactionWorkID = "", ""
	staged := l.bootstrapPath(s)
	parent := filepath.Dir(staged)
	if inBin {
		if err := prepareDirectory(parent, false); err != nil {
			return false, err
		}
	}
	created, err := createInstallDirectory(staged)
	if err != nil {
		return !created && bootstrapLocationUnavailable(err), fmt.Errorf("prepare GridGrind bootstrap in %q: %w", parent, err)
	}
	if !created {
		return false, refuseScratch(staged)
	}
	work := filepath.Join(staged, transactionWorkName)
	defer func() {
		if result == nil {
			return
		}
		var cleanup error
		if s.TransactionWorkID != "" {
			cleanup = removeOwned(work, s.TransactionWorkID)
		}
		if s.ScratchID != "" {
			cleanup = errors.Join(cleanup, removeOwned(staged, s.ScratchID))
		}
		retry = retry && cleanup == nil
		if cleanup != nil {
			result = errors.Join(result, cleanup)
		}
	}()
	s.ScratchID, err = fileIdentity(staged)
	if err != nil {
		return false, err
	}
	created, err = createInstallDirectory(work)
	if err != nil {
		return false, err
	}
	if !created {
		return false, refuseScratch(work)
	}
	s.TransactionWorkID, err = fileIdentity(work)
	if err != nil {
		return false, err
	}
	if err := l.writeState(s, work, false); err != nil {
		return bootstrapLocationUnavailable(err), fmt.Errorf("publish first installation record from %q on the same filesystem as %q: %w", parent, l.data, err)
	}
	return false, nil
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
		if err := verifyInstallDirectory(l.bin, s.PrivateBinID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	staged := l.bootstrapPath(s)
	path := l.scratch()
	if _, err := os.Lstat(path); errors.Is(err, os.ErrNotExist) {
		path = staged
	} else if err != nil {
		return err
	}
	if path == staged && s.BootstrapInBin {
		if err := prepareDirectory(l.bin, false); err != nil {
			return err
		}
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
	s.BootstrapTemp, s.BootstrapInBin = "", false
	return l.save(s)
}
