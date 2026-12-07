package main

import (
	"context"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
)

func TestRelativeLocationFlagsAreRefused(t *testing.T) {
	for _, flag := range []string{"--data-dir", "--bin-dir"} {
		t.Run(flag, func(t *testing.T) {
			err := run(context.Background(), []string{"uninstall", flag, filepath.Join("relative", "gridgrind")}, io.Discard)
			if err == nil || !strings.Contains(err.Error(), flag) || !strings.Contains(err.Error(), "absolute") {
				t.Fatalf("expected an absolute-path usage error for %s: %v", flag, err)
			}
			if _, ok := err.(usageError); !ok {
				t.Fatalf("expected a usage error, got %T", err)
			}
		})
	}
}

func TestLocationFlagsRefuseParentComponents(t *testing.T) {
	root, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	for _, flag := range []string{"--data-dir", "--bin-dir"} {
		t.Run(flag, func(t *testing.T) {
			path := filepath.Join(root, "first") + string(filepath.Separator) + ".." + string(filepath.Separator) + "second"
			args := []string{"uninstall", flag, path}
			if flag == "--bin-dir" {
				args = append(args, "--data-dir", root)
			}
			err := run(context.Background(), args, io.Discard)
			if err == nil || !strings.Contains(err.Error(), flag) || !strings.Contains(err.Error(), "parent") {
				t.Fatalf("expected a parent-component usage error for %s: %v", flag, err)
			}
			if _, ok := err.(usageError); !ok {
				t.Fatalf("expected a usage error, got %T", err)
			}
		})
	}
}

func TestRemovalPreflightVerifiesPrivateBinIdentity(t *testing.T) {
	root, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	l := locations{data: filepath.Join(root, "data"), bin: filepath.Join(root, "bin")}
	if runtime.GOOS == "windows" {
		l.bin = filepath.Join(l.data, "bin")
	}
	recordedBin := filepath.Join(root, "recorded-bin")
	for _, path := range []string{l.data, l.scratch(), l.transactionWork(), l.bin, recordedBin} {
		if err := prepareDirectory(path, true); err != nil {
			t.Fatal(err)
		}
	}
	scratchID, err := fileIdentity(l.scratch())
	if err != nil {
		t.Fatal(err)
	}
	binID, err := fileIdentity(recordedBin)
	if err != nil {
		t.Fatal(err)
	}
	workID, err := fileIdentity(l.transactionWork())
	if err != nil {
		t.Fatal(err)
	}
	s := &state{ScratchID: scratchID, TransactionWorkID: workID, PrivateBinID: binID}
	if err := l.removalPreflight(s); err == nil || !strings.Contains(err.Error(), "directory has changed") {
		t.Fatalf("expected preflight to refuse a different directory: %v", err)
	}
	if err := os.Remove(l.bin); err != nil {
		t.Fatal(err)
	}
	if err := l.removalPreflight(s); err != nil {
		t.Fatalf("an absent directory does not require removal: %v", err)
	}
}
