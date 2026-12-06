//go:build darwin || linux

package main

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"

	"golang.org/x/sys/unix"
)

func discardStage(scratch, scratchID string, stage object) error {
	return inspectOrDiscardStage(scratch, scratchID, stage, false)
}

func verifyEmptyStage(scratch, scratchID string, stage object) error {
	return inspectOrDiscardStage(scratch, scratchID, stage, true)
}

func inspectOrDiscardStage(scratch, scratchID string, stage object, emptyOnly bool) error {
	parent, err := openProtectedDirectory(scratch, false, true)
	if err != nil {
		return err
	}
	defer unix.Close(parent)
	id, err := fileIdentityAt(parent, ".")
	if err != nil {
		return err
	}
	if id != scratchID {
		return refuseScratch(scratch)
	}

	path := filepath.Join(scratch, stage.Path)
	child, err := unix.Openat(parent, stage.Path, directoryFlags, 0)
	if !emptyOnly && errors.Is(err, os.ErrNotExist) {
		return nil
	}
	if err != nil {
		return fmt.Errorf("open recorded stage %q: %w", path, err)
	}
	err = discardStageDirectory(parent, stage.Path, path, child, stage.ID, emptyOnly)
	if err != nil {
		return fmt.Errorf("check incomplete stage %q: %w", path, err)
	}
	return nil
}

// The checked scratch excludes writers from other accounts. Each further
// directory is opened without following links and removed relative to its
// checked parent, after confirming the entry is the opened directory.
func discardStageDirectory(parent int, name, path string, fd int, recorded string, emptyOnly bool) error {
	directory := os.NewFile(uintptr(fd), path)
	defer directory.Close()
	if err := checkSameMount(parent, fd); err != nil {
		return err
	}
	if _, err := inspectDirectory(fd, path, true); err != nil {
		return err
	}
	id, err := fileIdentityAt(fd, ".")
	if err != nil {
		return err
	}
	if recorded != "" && id != recorded {
		return refuseScratch(path)
	}
	names, err := directory.Readdirnames(-1)
	if err != nil {
		return err
	}
	if emptyOnly {
		if len(names) != 0 {
			return refuseScratch(path)
		}
		return nil
	}
	for _, child := range names {
		childPath := filepath.Join(path, child)
		var info unix.Stat_t
		if err := unix.Fstatat(fd, child, &info, unix.AT_SYMLINK_NOFOLLOW); err != nil {
			return &os.PathError{Op: "inspect stage entry", Path: childPath, Err: err}
		}
		if info.Mode&unix.S_IFMT == unix.S_IFDIR {
			childFD, err := unix.Openat(fd, child, directoryFlags, 0)
			if err != nil {
				return &os.PathError{Op: "open stage directory", Path: childPath, Err: err}
			}
			if err := discardStageDirectory(fd, child, childPath, childFD, "", false); err != nil {
				return err
			}
		} else if err := unix.Unlinkat(fd, child, 0); err != nil {
			return &os.PathError{Op: "unlink stage entry", Path: childPath, Err: err}
		}
	}
	actual, err := fileIdentityAt(parent, name)
	if err != nil {
		return err
	}
	if actual != id {
		return refuseScratch(path)
	}
	return unix.Unlinkat(parent, name, unix.AT_REMOVEDIR)
}
