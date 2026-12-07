//go:build darwin || linux

package main

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strconv"
	"strings"
	"syscall"
	"testing"
	"time"

	"golang.org/x/sys/unix"
)

func TestInstallerProcess(t *testing.T) {
	if pins, ok := os.LookupEnv("GRIDGRIND_INSTALLER_TEST_PINS"); ok {
		packagePins = pins
		for i, arg := range os.Args {
			if arg == "--" {
				os.Args = append(os.Args[:1], os.Args[i+1:]...)
				if os.Getenv("GRIDGRIND_INSTALLER_TEST_FAIL_OUTPUT") == "1" {
					os.Exit(exitCode(os.Args[1:], refusingOutput{os.Stdout}, os.Stderr))
				}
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
		name   string
	}{
		{syscall.SIGTERM, 143, "SIGTERM"},
		{syscall.SIGINT, 130, "SIGINT"},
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
			if want := "GridGrind installation interrupted by " + test.name + ".\n"; !strings.Contains(output.String(), want) {
				t.Errorf("installer diagnostics %q do not contain %q", &output, want)
			}
			if err := syscall.Kill(pid, 0); !errors.Is(err, syscall.ESRCH) {
				t.Errorf("health-check child %d was not reaped: %v", pid, err)
			}
			s, err := l.read()
			if err != nil || s.Active != "" || s.Activating != "" {
				t.Fatalf("interrupted install recorded activation: %v, %v", s, err)
			}
			if _, err := os.Lstat(l.command()); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("interrupted install published a command: %v", err)
			}
			installFixture(t, l, makeFixture(t, "0.80.0", "retry"))
			requireVersion(t, l, "0.80.0")
		})
	}
}

// The writer blocks on the real pipe first, then reports a failure to the CLI.
type refusingOutput struct{ io.Writer }

func (w refusingOutput) Write(p []byte) (int, error) {
	n, err := w.Writer.Write(p)
	if err != nil {
		return n, err
	}
	return n, errors.New("test output failure")
}

func fullOutputPipe(t *testing.T) (*os.File, *os.File, int) {
	t.Helper()
	reader, writer, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { reader.Close(); writer.Close() })
	fd := int(writer.Fd())
	if err := unix.SetNonblock(fd, true); err != nil {
		t.Fatal(err)
	}
	var filled int
	for _, size := range []int{4096, 1} {
		block := bytes.Repeat([]byte{'x'}, size)
		for {
			n, err := unix.Write(fd, block)
			if errors.Is(err, unix.EAGAIN) {
				break
			}
			if errors.Is(err, unix.EINTR) {
				continue
			}
			if err != nil {
				t.Fatal(err)
			}
			filled += n
		}
	}
	if err := unix.SetNonblock(fd, false); err != nil {
		t.Fatal(err)
	}
	return reader, writer, filled
}

func TestInstallStatusAfterActivation(t *testing.T) {
	for _, test := range []struct {
		name       string
		signal     syscall.Signal
		failOutput bool
	}{
		{name: "no signal"},
		{name: "SIGTERM", signal: syscall.SIGTERM},
		{name: "SIGINT", signal: syscall.SIGINT},
		{name: "output failure and SIGTERM", signal: syscall.SIGTERM, failOutput: true},
	} {
		t.Run(test.name, func(t *testing.T) {
			fixture := makeFixture(t, "0.80.0", "activated")
			l := testLocations(t)
			command := installerProcess(t, fixture.pins, "install", "--archive", fixture.path, "--data-dir", l.data, "--bin-dir", l.bin)
			reader, writer, filled := fullOutputPipe(t)
			var diagnostics bytes.Buffer
			command.Stdout, command.Stderr = writer, &diagnostics
			if test.failOutput {
				command.Env = append(command.Env, "GRIDGRIND_INSTALLER_TEST_FAIL_OUTPUT=1")
			}
			if err := command.Start(); err != nil {
				t.Fatal(err)
			}
			writer.Close()
			defer func() {
				if command.ProcessState == nil {
					_ = command.Process.Kill()
					_ = command.Wait()
				}
			}()
			var usable bool
			for deadline := time.Now().Add(10 * time.Second); time.Now().Before(deadline); time.Sleep(10 * time.Millisecond) {
				s, err := l.read()
				if err == nil && s.Active != "" && s.Activating == "" && s.Stage.Path == "" {
					out, err := exec.Command(l.command(), "version").Output()
					if err == nil && strings.TrimSpace(string(out)) == "GridGrind 0.80.0" {
						usable = true
						break
					}
				}
			}
			if !usable {
				t.Fatal("installation did not become usable while stdout was blocked")
			}
			if test.signal != 0 {
				if err := command.Process.Signal(test.signal); err != nil {
					t.Fatal(err)
				}
				// Give the signal handler time to receive the signal before stdout drains.
				time.Sleep(150 * time.Millisecond)
			}
			stdout, err := io.ReadAll(reader)
			if err != nil {
				t.Fatal(err)
			}
			err = command.Wait()
			if len(stdout) < filled || !strings.HasPrefix(string(stdout[filled:]), "GridGrind is installed.\n") {
				t.Errorf("missing success output after the pipe was drained")
			}
			if test.failOutput {
				var failure *exec.ExitError
				if !errors.As(err, &failure) || failure.ExitCode() != 1 || !strings.Contains(diagnostics.String(), "completed the installation but could not report the result: test output failure") {
					t.Errorf("expected the output failure, got %v: %s", err, &diagnostics)
				}
			} else if err != nil || diagnostics.Len() != 0 {
				t.Errorf("expected successful install, got %v: %s", err, &diagnostics)
			}
			requireVersion(t, l, "0.80.0")
		})
	}
}

func TestClosedStdoutReportsCompletedInstall(t *testing.T) {
	fixture := makeFixture(t, "0.80.0", "closed-stdout")
	l := testLocations(t)
	command := installerProcess(t, fixture.pins, "install", "--archive", fixture.path, "--data-dir", l.data, "--bin-dir", l.bin)

	reader, writer, err := os.Pipe()
	if err != nil {
		t.Fatal(err)
	}
	defer writer.Close()
	if err := reader.Close(); err != nil {
		t.Fatal(err)
	}

	var diagnostics bytes.Buffer
	command.Stdout, command.Stderr = writer, &diagnostics
	err = command.Run()
	var failure *exec.ExitError
	if !errors.As(err, &failure) || failure.ExitCode() != 1 {
		t.Errorf("expected exit 1 for closed stdout, got %v: %s", err, &diagnostics)
	}
	if message := diagnostics.String(); !strings.Contains(message, "GridGrind completed the installation but could not report the result") ||
		!strings.Contains(message, syscall.EPIPE.Error()) {
		t.Errorf("expected the completion diagnostic and broken-pipe error, got %q", message)
	}
	requireVersion(t, l, "0.80.0")
}
