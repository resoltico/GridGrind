//go:build !windows

package main

import (
	"archive/zip"
	"fmt"
	"os"
)

func newFrozenArchive() (*os.File, error) {
	file, err := os.CreateTemp("", "gridgrind-windows-archive-*")
	if err != nil {
		return nil, err
	}
	if err := os.Remove(file.Name()); err != nil {
		file.Close()
		return nil, err
	}
	return file, nil
}

func installPackageWithProvenance(string, identity, *zip.Reader, []byte) (string, error) {
	return "", fmt.Errorf("installation requires native Windows")
}

func uninstallPackage(string) error {
	return fmt.Errorf("uninstallation requires native Windows")
}
