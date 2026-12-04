package main

import (
	"os"
	"runtime"
	"testing"
)

func TestNativeExecutablePELayout(t *testing.T) {
	name, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(name)
	if err != nil {
		t.Fatal(err)
	}
	machine := map[string]uint16{"amd64": 0x8664, "arm64": 0xaa64}[runtime.GOARCH]
	members := packageMembers(machine)
	members[2].data = data
	if err := check(zipBytes(t, members), machine, jar); err != nil {
		t.Fatal(err)
	}
}
