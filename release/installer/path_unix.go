//go:build darwin || linux

package main

import "io"

func (l locations) registerPath(_ *state, _ io.Writer) error { return nil }
func (l locations) checkPathRemoval(s *state) error          { return nil }
func (l locations) removePath(s *state) error                { return nil }
