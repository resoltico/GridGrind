//go:build darwin || linux

package main

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"strconv"
	"strings"
	"syscall"
	"testing"
	"time"
)

func TestInstallerProcess(t *testing.T) {
	if pins, ok := os.LookupEnv("GRIDGRIND_INSTALLER_TEST_PINS"); ok {
		packagePins = pins
		for i, arg := range os.Args {
			if arg == "--" {
				os.Args = append(os.Args[:1], os.Args[i+1:]...)
				main()
				os.Exit(0)
			}
		}
		t.Fatal("missing installer arguments")
	}
}

func installerProcess(t *testing.T, pins identity, args ...string) *exec.Cmd {
	t.Helper()
	ctx, cancel := context.WithTimeout(context.Background(), 20*time.Second)
	t.Cleanup(cancel)
	encoded, err := json.Marshal(pins)
	if err != nil {
		t.Fatal(err)
	}
	command := exec.CommandContext(ctx, os.Args[0], append([]string{"-test.run=^TestInstallerProcess$", "--"}, args...)...)
	command.Env = append(os.Environ(), "GRIDGRIND_INSTALLER_TEST_PINS="+string(encoded))
	return command
}

func TestSignalReapsHealthCheck(t *testing.T) {
	for _, test := range []struct {
		signal syscall.Signal
		code   int
	}{
		{syscall.SIGTERM, 143},
		{syscall.SIGINT, 130},
	} {
		t.Run(test.signal.String(), func(t *testing.T) {
			pidFile := filepath.Join(t.TempDir(), "health.pid")
			t.Setenv("GRIDGRIND_HEALTH_TEST_PID", pidFile)
			java := "#!/bin/sh\nprintf '%s\\n' \"$$\" > \"$GRIDGRIND_HEALTH_TEST_PID\"\nexec /bin/sleep 120\n"
			fixture := makeFixtureWithJava(t, "0.80.0", "slow", java)
			l := testLocations(t)
			command := installerProcess(t, fixture.pins, "install", "--archive", fixture.path, "--data-dir", l.data, "--bin-dir", l.bin)
			var output bytes.Buffer
			command.Stdout, command.Stderr = &output, &output
			if err := command.Start(); err != nil {
				t.Fatal(err)
			}
			defer func() {
				if command.ProcessState == nil {
					_ = command.Process.Kill()
					_ = command.Wait()
				}
			}()
			var pid int
			for deadline := time.Now().Add(10 * time.Second); time.Now().Before(deadline); time.Sleep(10 * time.Millisecond) {
				raw, _ := os.ReadFile(pidFile)
				if strings.HasSuffix(string(raw), "\n") {
					pid, _ = strconv.Atoi(strings.TrimSpace(string(raw)))
					break
				}
			}
			if pid < 2 {
				t.Fatal("the staged health check did not start")
			}
			defer func() {
				if !errors.Is(syscall.Kill(pid, 0), syscall.ESRCH) {
					_ = syscall.Kill(pid, syscall.SIGKILL)
				}
			}()
			if err := command.Process.Signal(test.signal); err != nil {
				t.Fatal(err)
			}
			var exit *exec.ExitError
			if err := command.Wait(); !errors.As(err, &exit) || exit.ExitCode() != test.code {
				t.Errorf("installer exit: %v, want %d\n%s", err, test.code, &output)
			}
			if err := syscall.Kill(pid, 0); !errors.Is(err, syscall.ESRCH) {
				t.Errorf("health-check child %d was not reaped: %v", pid, err)
			}
		})
	}
}
