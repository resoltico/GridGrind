//go:build darwin || linux

package main

import (
	"bytes"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

func TestInstallReportsLockContention(t *testing.T) {
	l := testLocations(t)
	pidFile := filepath.Join(t.TempDir(), "health.pid")
	t.Setenv("GRIDGRIND_HEALTH_TEST_PID", pidFile)
	java := "#!/bin/sh\nprintf '%s\\n' \"$$\" > \"$GRIDGRIND_HEALTH_TEST_PID\"\nexec /bin/sleep 120\n"
	fixture := makeFixtureWithJava(t, "0.80.0", "lock", java)
	var output bytes.Buffer
	args := []string{"install", "--archive", fixture.path, "--data-dir", l.data, "--bin-dir", l.bin}
	owner := installerProcess(t, fixture.pins, args...)
	owner.Stdout, owner.Stderr = &output, &output
	if err := owner.Start(); err != nil {
		t.Fatal(err)
	}
	defer func() {
		_ = owner.Process.Signal(os.Interrupt)
		_ = owner.Wait()
	}()
	for deadline := time.Now().Add(10 * time.Second); ; time.Sleep(10 * time.Millisecond) {
		if raw, err := os.ReadFile(pidFile); err == nil && strings.HasSuffix(string(raw), "\n") {
			break
		}
		if time.Now().After(deadline) {
			t.Fatal("the first installer did not reach its health check")
		}
	}
	const want = "Another GridGrind installer is operating on this location or a related installation. Retry after it finishes."
	for _, bin := range []string{l.bin, filepath.Join(filepath.Dir(l.bin), "other", "bin")} {
		args[len(args)-1] = bin
		got, err := installerProcess(t, fixture.pins, args...).CombinedOutput()
		if exit, ok := err.(*exec.ExitError); !ok || exit.ExitCode() != 1 || strings.TrimSpace(string(got)) != fmt.Sprintf("GridGrind operation refused: %s", want) {
			t.Errorf("concurrent install: %v\n%s", err, got)
		}
		if bin != l.bin {
			if _, err := os.Lstat(filepath.Dir(bin)); !os.IsNotExist(err) {
				t.Errorf("the contending installer changed command paths before locking the data parent: %v", err)
			}
		}
	}
}
