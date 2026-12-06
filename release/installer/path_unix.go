//go:build darwin || linux

package main

func (l locations) registerPath(s *state) error     { return nil }
func (l locations) checkPathRemoval(s *state) error { return nil }
func (l locations) removePath(s *state) error       { return nil }
