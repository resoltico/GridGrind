// This unsigned fixture has one effect: create a witness beside its own executable.
package main

import (
	"os"
	"path/filepath"
)

func main() {
	self, err := os.Executable()
	if err != nil {
		os.Exit(41)
	}
	file, err := os.OpenFile(filepath.Join(filepath.Dir(self), "launched.witness"), os.O_CREATE|os.O_EXCL|os.O_WRONLY, 0o600)
	if err != nil {
		os.Exit(42)
	}
	_, writeErr := file.WriteString("GridGrind attachment fixture ran\n")
	if closeErr := file.Close(); writeErr != nil || closeErr != nil {
		os.Exit(43)
	}
	os.Exit(37)
}
