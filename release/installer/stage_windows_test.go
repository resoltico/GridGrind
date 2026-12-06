package main

import (
	"context"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"syscall"
	"testing"
	"time"

	"golang.org/x/sys/windows"
)

const stageInterruptFixture = "GRIDGRIND_STAGE_INTERRUPT_FIXTURE"

func verifyInterruptedWindowsExtraction(t *testing.T, installer, archive string) {
	t.Helper()
	for _, method := range []string{"TerminateProcess", "CTRL_BREAK_EVENT"} {
		t.Run(method, func(t *testing.T) {
			parent := privateWorkbookParent(t)
			data, bin := filepath.Join(parent, "data"), filepath.Join(parent, "bin")
			install := []string{"install", "--archive", archive, "--data-dir", data, "--bin-dir", bin}
			ctx, cancel := context.WithTimeout(t.Context(), 45*time.Second)
			defer cancel()
			helper := exec.CommandContext(ctx, os.Args[0], "-test.run=^TestStageInterruptFixture$", "-test.v")
			helper.Env = append(os.Environ(), stageInterruptFixture+"="+method,
				"GRIDGRIND_STAGE_TEST_DATA="+data, "GRIDGRIND_STAGE_TEST_BIN="+bin)
			helper.SysProcAttr = &syscall.SysProcAttr{CreationFlags: windows.CREATE_NEW_CONSOLE}
			output, err := helper.CombinedOutput()
			if err != nil {
				t.Fatalf("interrupt installer during extraction: %v\n%s", err, output)
			}
			t.Logf("%s", output)
			output, err = exec.Command(installer, install...).CombinedOutput()
			if err != nil {
				t.Fatalf("retry interrupted install: %v\n%s", err, output)
			}
			output, err = exec.Command(filepath.Join(bin, "gridgrind.exe"), "version").CombinedOutput()
			if err != nil {
				t.Fatalf("run recovered GridGrind: %v\n%s", err, output)
			}
			t.Logf("%s", output)
			output, err = exec.Command(installer, "uninstall", "--data-dir", data).CombinedOutput()
			if err != nil {
				t.Fatalf("uninstall recovered GridGrind: %v\n%s", err, output)
			}
			if _, err := os.Stat(data); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("installer-created data directory after uninstall: %v", err)
			}
		})
	}
}

func TestStageInterruptFixture(t *testing.T) {
	method := os.Getenv(stageInterruptFixture)
	if method == "" {
		return
	}
	data, bin := os.Getenv("GRIDGRIND_STAGE_TEST_DATA"), os.Getenv("GRIDGRIND_STAGE_TEST_BIN")
	ctx, cancel := context.WithTimeout(t.Context(), 30*time.Second)
	defer cancel()
	command := exec.CommandContext(ctx, os.Getenv("GRIDGRIND_QUALIFIED_INSTALLER"), "install",
		"--archive", os.Getenv("GRIDGRIND_QUALIFIED_ARCHIVE"), "--data-dir", data, "--bin-dir", bin)
	command.SysProcAttr = &syscall.SysProcAttr{CreationFlags: windows.CREATE_NEW_PROCESS_GROUP}
	command.Stdout, command.Stderr = os.Stdout, os.Stderr
	if err := command.Start(); err != nil {
		t.Fatal(err)
	}
	defer func() {
		_ = command.Process.Kill()
		_ = command.Wait()
	}()
	ticker := time.NewTicker(5 * time.Millisecond)
	defer ticker.Stop()
	for !stageHasEntries(data) {
		select {
		case <-ctx.Done():
			t.Fatal("installer did not reach extraction")
		case <-ticker.C:
		}
	}
	var err error
	switch method {
	case "TerminateProcess":
		err = command.Process.Kill()
	case "CTRL_BREAK_EVENT":
		err = windows.GenerateConsoleCtrlEvent(windows.CTRL_BREAK_EVENT, uint32(command.Process.Pid))
	default:
		t.Fatal(fmt.Errorf("unknown interruption method %q", method))
	}
	if err != nil {
		t.Fatal(err)
	}
	var exit *exec.ExitError
	if err := command.Wait(); !errors.As(err, &exit) || ctx.Err() != nil {
		t.Fatalf("expected the interrupted installer to exit: %v", err)
	}
	if !stageHasEntries(data) {
		t.Fatal("interruption did not leave a populated stage")
	}
	t.Logf("Installer stopped with %s during extraction: %s", method, exit)
}

func stageHasEntries(data string) bool {
	stages, _ := filepath.Glob(filepath.Join(data, scratchName, transactionWorkName, ".stage-*"))
	for _, stage := range stages {
		if entries, err := os.ReadDir(stage); err == nil && len(entries) > 0 {
			return true
		}
	}
	return false
}
