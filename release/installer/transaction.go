package main

import (
	"errors"
	"os"
	"path/filepath"
	"runtime"
	"strings"
)

const transactionWorkName = ".transaction"

func (l locations) transactionWork() string {
	return filepath.Join(l.scratch(), transactionWorkName)
}

func (l locations) checkTransactionWork(s *state) error {
	if err := l.checkScratch(s); err != nil {
		return err
	}
	if err := prepareDirectory(l.scratch(), false); err != nil {
		return err
	}
	work := l.transactionWork()
	if err := prepareDirectory(work, false); err != nil {
		return err
	}
	return verifyScratchIdentity(work, s.TransactionWorkID)
}

func (l locations) transactionExtras(s *state) ([]object, error) {
	if err := l.checkTransactionWork(s); err != nil {
		if s.Removing && errors.Is(err, os.ErrNotExist) {
			return nil, nil
		}
		return nil, err
	}
	work := l.transactionWork()
	entries, err := os.ReadDir(work)
	if err != nil {
		return nil, err
	}
	var extras []object
	for _, entry := range entries {
		name := entry.Name()
		path := filepath.Join(work, name)
		switch name {
		case s.Stage.Path:
			var err error
			if complete, ok := s.Installed[s.StageTarget]; ok {
				err = inspectTree(path, complete.Entries, false)
			} else {
				err = verifyScratchIdentity(path, s.Stage.ID)
			}
			if err != nil {
				return nil, err
			}
			continue
		case s.GenerationsTemp:
			if err := verifyEmptyStage(work, s.TransactionWorkID, object{name, s.GenerationsID}); err != nil {
				return nil, err
			}
			continue
		}
		info, err := entry.Info()
		if err != nil {
			return nil, err
		}
		switch {
		case provisionalStageName(name) && info.IsDir():
			id, err := fileIdentity(path)
			if err != nil {
				return nil, err
			}
			if err := verifyEmptyStage(work, s.TransactionWorkID, object{name, id}); err != nil {
				return nil, err
			}
			extras = append(extras, object{Path: path, ID: id})
			continue
		case strings.HasPrefix(entry.Name(), ".record-") && info.Mode().IsRegular():
		case strings.HasPrefix(entry.Name(), ".gridgrind-publish-") &&
			(info.Mode().IsRegular() || runtime.GOOS != "windows" && info.Mode()&os.ModeSymlink != 0):
		default:
			return nil, refuseScratch(path)
		}
		if path == s.Switch.Temporary {
			if err := verifyScratchIdentity(path, s.Switch.Command.ID); err != nil {
				return nil, err
			}
			if s.Activating != "" {
				continue
			}
		}
		id, err := fileIdentity(path)
		if err != nil {
			return nil, err
		}
		extras = append(extras, object{Path: path, ID: id})
	}
	return extras, nil
}

func (l locations) recoverTransactionWork(s *state) error {
	extras, err := l.transactionExtras(s)
	if err != nil {
		return err
	}
	for _, entry := range extras {
		if err := removeOwned(entry.Path, entry.ID); err != nil {
			return err
		}
	}
	return nil
}

// MkdirTemp appends a decimal suffix. A provisional directory is empty
// because extraction starts only after its identity has been recorded.
func provisionalStageName(name string) bool {
	suffix, ok := strings.CutPrefix(name, ".stage-")
	return ok && suffix != "" && strings.IndexFunc(suffix, func(r rune) bool {
		return r < '0' || r > '9'
	}) == -1
}
