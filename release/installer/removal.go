package main

import (
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"

	"gridgrind/installer/internal/installlayout"
)

type installationEntryBusy struct {
	path  string
	cause error
}

func (failure *installationEntryBusy) Error() string {
	return fmt.Sprintf("cannot remove %q: %v", failure.path, failure.cause)
}

func (failure *installationEntryBusy) Unwrap() error { return failure.cause }

func (l locations) removePublic(s *state) error {
	// Withdraw the command before removing its binding or runtime.
	for index := len(s.Public) - 1; index >= 0; index-- {
		item := s.Public[index]
		for _, name := range []string{item.Command.Path, item.Temporary} {
			if err := removeOwned(name, item.Command.ID); err != nil && !errors.Is(err, os.ErrNotExist) {
				return err
			}
		}
	}
	return nil
}

func (l locations) removalPreflight(s *state) error {
	if err := l.inspectScratch(s); err != nil {
		return err
	}
	if err := l.inspectRoot(s); err != nil {
		return err
	}
	if s.PrivateBinID != "" {
		if err := verifyInstallDirectory(l.bin, s.PrivateBinID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	for _, item := range s.Public {
		if id, err := fileIdentity(item.Command.Path); err == nil && id != item.Command.ID {
			return fmt.Errorf("unowned command at %q", item.Command.Path)
		} else if err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	for name := range s.Installed {
		if err := checkGenerationIdle(l.generation(name)); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	return l.checkPathRemoval(s)
}

func uninstallRelease(l locations, explicitBin bool, output io.Writer) (err error) {
	defer func() {
		if _, busy := errors.AsType[*installationEntryBusy](err); busy {
			err = fmt.Errorf("%w. Another program, often an antivirus scan, may be using this path. Close any program using it and run uninstall again", err)
		}
	}()
	if err := prepareDirectory(l.data, false); errors.Is(err, os.ErrNotExist) {
		fmt.Fprintln(output, "GridGrind is not installed.")
		return nil
	} else if err != nil {
		return err
	}
	s, err := l.read()
	if errors.Is(err, os.ErrNotExist) {
		if _, err := os.Lstat(l.scratch()); err == nil {
			return refuseScratch(l.scratch())
		} else if !errors.Is(err, os.ErrNotExist) {
			return err
		}
		fmt.Fprintln(output, "GridGrind is not installed.")
		return nil
	}
	if err != nil {
		return err
	}
	if explicitBin && s.Bin != l.bin {
		return fmt.Errorf("the installed command directory is %q", s.Bin)
	}
	l.bin = s.Bin
	if err := l.refuseOldState(); err != nil {
		return err
	}
	lockBin := l.bin
	if err := prepareDirectory(l.bin, false); errors.Is(err, os.ErrNotExist) {
		lockBin = ""
	} else if err != nil {
		return err
	}
	unlock, err := lockLocations(l.data, lockBin)
	if err != nil {
		return err
	}
	defer unlock()
	s, err = l.read()
	if err != nil {
		return err
	}
	if s.Bin != l.bin {
		return fmt.Errorf("installed command directory changed during removal")
	}
	if err := l.finishBootstrap(s); err != nil {
		return err
	}
	if err := l.removalPreflight(s); err != nil {
		return err
	}
	if err := l.recoverTransactionWork(s); err != nil {
		return err
	}
	resumed := s.Removing
	if !s.Removing {
		if err := l.recoverStage(s); err != nil {
			return err
		}
		s.Removing = true
		if err := l.save(s); err != nil {
			return err
		}
	}
	if err := l.removePublic(s); err != nil {
		return err
	}
	if err := l.removePath(s); err != nil {
		return err
	}
	if s.Switch.Command.ID != "" {
		active := filepath.Join(l.data, installlayout.Active)
		if id, err := fileIdentity(active); err == nil && (id == s.Switch.Command.ID || id == s.ActiveID) {
			if err := removeOwned(active, id); err != nil {
				return err
			}
		} else if !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("the active selector was replaced")
		}
		if err := removeOwned(s.Switch.Temporary, s.Switch.Command.ID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	for name, release := range s.Installed {
		if err := deleteTree(l.generation(name), release.Entries); err != nil {
			return err
		}
	}
	if s.GenerationsID != "" {
		if err := removeOwned(l.generation(""), s.GenerationsID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	if s.GenerationsTemp != "" {
		if err := removeOwned(filepath.Join(l.transactionWork(), s.GenerationsTemp), s.GenerationsID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	if s.PrivateBinID != "" {
		if err := removeEmptyInstallDirectory(l.bin, s.PrivateBinID); err != nil {
			return err
		}
	}
	if err := removeOwned(l.transactionWork(), s.TransactionWorkID); err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	if err := removeOwned(l.scratch(), s.ScratchID); err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	record := filepath.Join(l.data, stateName)
	id, err := fileIdentity(record)
	if err != nil {
		return err
	}
	if err := removeOwned(record, id); err != nil {
		return err
	}
	if s.DataCreated {
		if err := removeEmptyInstallDirectory(l.data, s.DataID); err != nil {
			// The record must survive a refused final removal so uninstall can retry it.
			if verifyErr := verifyInstallDirectory(l.data, s.DataID); verifyErr != nil {
				return errors.Join(err, verifyErr)
			}
			return errors.Join(err, l.writeState(s, l.data, false))
		}
	}
	if resumed {
		fmt.Fprintln(output, "GridGrind removal resumed and completed.")
	} else {
		fmt.Fprintln(output, "GridGrind was removed.")
	}
	return nil
}

func verifyInstallDirectory(path, recorded string) error {
	id, err := fileIdentity(path)
	if err != nil {
		return err
	}
	if id != recorded {
		return fmt.Errorf("the installed directory has changed at %q", path)
	}
	return nil
}

func removeEmptyInstallDirectory(path, recorded string) error {
	if err := verifyInstallDirectory(path, recorded); errors.Is(err, os.ErrNotExist) {
		return nil
	} else if err != nil {
		return err
	}
	entries, err := os.ReadDir(path)
	if err != nil || len(entries) != 0 {
		return err
	}
	return removeOwned(path, recorded)
}
