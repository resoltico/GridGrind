//go:build darwin || linux

package main

import (
	"crypto/rand"
	"os"
	"path/filepath"

	"golang.org/x/sys/unix"
)

func newFrozenArchive() (*os.File, error) {
	temp, err := filepath.EvalSymlinks(os.TempDir())
	if err != nil {
		return nil, err
	}
	parent, err := openProtectedDirectory(temp, false, false)
	if err != nil {
		return nil, err
	}
	defer unix.Close(parent)

	name := "gridgrind-archive-" + rand.Text()
	fd, err := unix.Openat(parent, name, unix.O_RDWR|unix.O_CREAT|unix.O_EXCL|unix.O_NOFOLLOW|unix.O_CLOEXEC, 0o600)
	if err != nil {
		return nil, err
	}
	// The private file stays usable through its descriptor and leaves no
	// namespace entry behind if verification is interrupted.
	if err := unix.Unlinkat(parent, name, 0); err != nil {
		unix.Close(fd)
		return nil, err
	}
	return os.NewFile(uintptr(fd), filepath.Join(temp, name)), nil
}
