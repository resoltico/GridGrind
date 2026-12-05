//go:build !windows

package main

import "os"

func openArchiveSource(name string) (*os.File, error) {
	return os.Open(name)
}

func requireArchiveSourceStreams(*os.File) error {
	// Non-Windows builds verify transport only and never extract or install.
	return nil
}
