package main

import (
	"bufio"
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"

	"golang.org/x/sys/windows"
	"gridgrind/windows-archive/internal/installlayout"
)

const recoveryDirectoryEnv = "GRIDGRIND_RECOVERY_TEST_DIRECTORY"
const recoveryBoundaryEnv = "GRIDGRIND_RECOVERY_TEST_BOUNDARY"

func TestWindowsRecoveryAfterForcedProcessExit(t *testing.T) {
	oldPins := packagePins
	defer func() { packagePins = oldPins }()
	for _, boundary := range []string{"owner-published", "launcher-removed"} {
		t.Run(boundary, func(t *testing.T) {
			directory := privateTestParent(t)
			const preserved = "user-owned workbook"
			caller := filepath.Join(directory, "caller-owned.xlsx")
			if err := os.WriteFile(caller, []byte(preserved), 0o600); err != nil {
				t.Fatal(err)
			}
			if boundary == "launcher-removed" {
				if err := installFixture(t, directory, "1.0.0", false); err != nil {
					t.Fatal(err)
				}
			}
			launcher := filepath.Join(directory, installlayout.Launcher)
			uninstall := func() error { return run([]string{"uninstall", "-install-dir", directory}, io.Discard) }
			killRecoveryWorker(t, directory, boundary, func() {
				if err := uninstall(); err == nil || !strings.Contains(err.Error(), "another operation owns") {
					t.Fatalf("an operation progressed past the live installation lock: %v", err)
				}
				if _, err := os.Lstat(launcher); !errors.Is(err, os.ErrNotExist) {
					t.Fatalf("the interrupted boundary already has a public command: %v", err)
				}
			})
			if boundary == "owner-published" {
				if err := installFixture(t, directory, "1.0.0", false); err != nil {
					t.Fatalf("install could not finish after forced process exit: %v", err)
				}
				if _, err := os.Stat(launcher); err != nil {
					t.Fatalf("install retry did not publish the launcher: %v", err)
				}
			} else {
				if _, err := os.Stat(filepath.Join(directory, installlayout.Removal)); err != nil {
					t.Fatalf("no durable removal journal survived the forced process exit: %v", err)
				}
				if err := installFixture(t, directory, "1.0.0", false); err == nil || !strings.Contains(err.Error(), "interrupted") {
					t.Fatalf("install did not require finishing the interrupted uninstall: %v", err)
				}
			}
			for range 2 {
				if err := uninstall(); err != nil {
					t.Fatalf("uninstall could not recover and cleanly repeat: %v", err)
				}
			}
			remaining, err := os.ReadDir(directory)
			if err != nil || len(remaining) != 1 || remaining[0].Name() != filepath.Base(caller) {
				t.Fatalf("unexpected remnants after interruption recovery: %v (%v)", remaining, err)
			}
			if contents, err := os.ReadFile(caller); err != nil || string(contents) != preserved {
				t.Fatalf("recovery changed the caller file: %q (%v)", contents, err)
			}
		})
	}
}

func killRecoveryWorker(t *testing.T, directory, boundary string, whileLocked func()) {
	t.Helper()
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	ctx, cancel := context.WithTimeout(context.Background(), 20*time.Second)
	defer cancel()
	worker := exec.CommandContext(ctx, self, "-test.run=^TestWindowsRecoveryWorker$")
	worker.Env = append(os.Environ(), recoveryDirectoryEnv+"="+directory, recoveryBoundaryEnv+"="+boundary)
	worker.Stderr = os.Stderr
	output, err := worker.StdoutPipe()
	if err != nil {
		t.Fatal(err)
	}
	if err := worker.Start(); err != nil {
		t.Fatal(err)
	}
	waited := false
	defer func() {
		if !waited {
			cancel()
			_ = worker.Wait()
		}
	}()
	line, err := bufio.NewReader(output).ReadString('\n')
	if err != nil || strings.TrimSpace(line) != boundary {
		t.Fatalf("worker never reached %s: %q (%v)", boundary, line, err)
	}
	whileLocked()
	if err := worker.Process.Kill(); err != nil {
		t.Fatalf("forcibly stopping the lock owner: %v", err)
	}
	var killed *exec.ExitError
	err = worker.Wait()
	waited = true
	if !errors.As(err, &killed) {
		t.Fatalf("the worker did not report forced process termination: %v", err)
	}
}

func TestWindowsRecoveryWorker(t *testing.T) {
	directory := os.Getenv(recoveryDirectoryEnv)
	if directory == "" {
		return
	}
	boundary := os.Getenv(recoveryBoundaryEnv)
	err := withParent(directory, func(parent windows.Handle, key directoryKey, sid *windows.SID, acl *windows.SECURITY_DESCRIPTOR) error {
		var err error
		switch boundary {
		case "owner-published":
			target := map[string]string{"amd64": "windows-x64", "arm64": "windows-arm64"}[runtime.GOARCH]
			err = initializeState(parent, ownerRecord{Schema: 1, Parent: key, Target: target}, acl)
		case "launcher-removed":
			err = beginInterruptedRemoval(parent, key, sid)
		default:
			return fmt.Errorf("unknown recovery boundary %q", boundary)
		}
		if err != nil {
			return err
		}
		fmt.Println(boundary)
		time.Sleep(time.Minute)
		return fmt.Errorf("worker was not forcibly stopped")
	})
	if err != nil {
		t.Fatal(err)
	}
}

func beginInterruptedRemoval(parent windows.Handle, key directoryKey, sid *windows.SID) (err error) {
	snapshot, err := readSnapshot(parent, key, sid)
	if err != nil {
		return err
	}
	bound, err := bindOwned(parent, snapshot.Entries, true, false)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, closeStage(bound, false)) }()
	entries, err := pinRemovalEntries(snapshot.Entries, bound)
	if err != nil {
		return err
	}
	last := len(entries) - 1
	if entries[last].Name != installlayout.Launcher {
		return fmt.Errorf("first removal does not own the public launcher")
	}
	data, err := removalBytes(removalPlan{snapshot.Owner, entries})
	if err != nil {
		return err
	}
	if err := atomicFile(parent, parent, installlayout.Removal, data, false); err != nil {
		return err
	}
	launcher := bound[last:]
	bound = bound[:last]
	return closeStage(launcher, true)
}
