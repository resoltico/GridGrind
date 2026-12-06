package main

import (
	"fmt"
	"path/filepath"
	"strings"
)

func (l locations) registerPath(s *state) error {
	if s.PathApplied {
		return nil
	}
	current, err := readUserPath()
	if err != nil {
		return err
	}
	if s.Path == nil {
		if strings.ContainsAny(l.bin, ";%") {
			return fmt.Errorf("command directory cannot be represented in Windows PATH")
		}
		for _, entry := range strings.Split(current.Value, ";") {
			if strings.EqualFold(filepath.Clean(entry), l.bin) {
				return nil
			}
		}
		next := current
		next.Exists = true
		if !current.Exists {
			next.Kind = 1 // REG_SZ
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
			return fmt.Errorf("user PATH changed on Windows while installing GridGrind")
		}
		if err := writeUserPath(current, s.Path.After); err != nil {
			return err
		}
	}
	notifyUserPath()
	s.PathApplied = true
	return l.save(s)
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
