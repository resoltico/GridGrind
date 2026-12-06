package main

import (
	"fmt"
	"io"
	"path/filepath"
	"strings"

	"golang.org/x/sys/windows/registry"
)

func (l locations) registerPath(s *state, output io.Writer) error {
	if s.PathApplied {
		return nil
	}
	if strings.ContainsAny(l.bin, ";%") {
		return l.leavePathUnchanged(s, output, fmt.Errorf("the command directory cannot be represented in Windows PATH"))
	}
	current, err := readUserPath()
	if err != nil {
		return l.leavePathUnchanged(s, output, err)
	}
	createdReceipt := s.Path == nil
	if createdReceipt {
		for _, entry := range strings.Split(current.Value, ";") {
			if strings.EqualFold(filepath.Clean(entry), l.bin) {
				return nil
			}
		}
		next := current
		next.Exists = true
		if !current.Exists {
			next.Kind = registry.SZ
			next.TrailingNULs = 1
		}
		if current.Value == "" {
			next.Value = l.bin
		} else {
			next.Value += ";" + l.bin
		}
		s.Path = &pathChange{Before: current, After: next}
		if err := l.save(s); err != nil {
			return err
		}
	}
	if current != s.Path.After {
		if current != s.Path.Before {
			return l.leavePathUnchanged(s, output, fmt.Errorf("the Windows user PATH changed during installation"))
		}
		if err := writeUserPath(current, s.Path.After); err != nil {
			// A receipt carried into recovery may represent an earlier successful edit.
			if createdReceipt {
				s.Path = nil
				if saveErr := l.save(s); saveErr != nil {
					return saveErr
				}
			}
			return l.leavePathUnchanged(s, output, err)
		}
	}
	notifyUserPath()
	s.PathApplied = true
	return l.save(s)
}

func (l locations) leavePathUnchanged(s *state, output io.Writer, reason error) error {
	if s.Path != nil {
		fmt.Fprintf(output, "GridGrind could not confirm a previous Windows user PATH edit: %v. Check whether %q is present before adding it manually, or run %q directly.\n",
			reason, l.bin, l.command())
		return nil
	}
	fmt.Fprintf(output, "GridGrind did not update the Windows user PATH: %v. Add %q to your user PATH manually or run %q directly.\n",
		reason, l.bin, l.command())
	return nil
}

func (l locations) pathAfterRemoval(s *state, current registryPath) (registryPath, error) {
	if s.Path == nil || !current.Exists || current == s.Path.Before {
		return current, nil
	}
	if current == s.Path.After {
		return s.Path.Before, nil
	}
	entries := strings.Split(current.Value, ";")
	match := -1
	for index, token := range entries {
		if token == l.bin {
			if match >= 0 {
				return current, fmt.Errorf("cannot identify the GridGrind PATH entry among duplicates of %q", l.bin)
			}
			match = index
		}
	}
	if match >= 0 {
		current.Value = strings.Join(append(entries[:match], entries[match+1:]...), ";")
	}
	return current, nil
}

func (l locations) checkPathRemoval(s *state) error {
	if s.Path == nil {
		return nil
	}
	current, err := readUserPath()
	if err != nil {
		return err
	}
	_, err = l.pathAfterRemoval(s, current)
	return err
}

func (l locations) removePath(s *state) error {
	if s.Path == nil {
		return nil
	}
	current, err := readUserPath()
	if err != nil {
		return err
	}
	next, err := l.pathAfterRemoval(s, current)
	if err != nil || current == next {
		return err
	}
	if err := writeUserPath(current, next); err != nil {
		return err
	}
	notifyUserPath()
	return nil
}
