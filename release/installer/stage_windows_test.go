package main

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"testing"
	"time"

	"golang.org/x/sys/windows"
)

const stageInterruptFixture = "GRIDGRIND_STAGE_INTERRUPT_FIXTURE"

func verifyInterruptedWindowsExtraction(t *testing.T, installer, archive string) {
	t.Helper()
	t.Run("recorded-stage-observation", verifyStageObservation)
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
	done := make(chan error, 1)
	go func() {
		done <- command.Wait()
		close(done)
	}()
	defer func() {
		_ = command.Process.Kill()
		<-done
	}()
	ticker := time.NewTicker(5 * time.Millisecond)
	defer ticker.Stop()
	for !stageHasEntries(data) {
		select {
		case err := <-done:
			t.Fatalf("installer exited before extraction: %v", err)
		case <-ctx.Done():
			t.Fatal("installer did not reach extraction")
		case <-ticker.C:
		}
	}
	var err error
	wantExit := uint32(1)
	switch method {
	case "TerminateProcess":
		err = command.Process.Kill()
	case "CTRL_BREAK_EVENT":
		err = windows.GenerateConsoleCtrlEvent(windows.CTRL_BREAK_EVENT, uint32(command.Process.Pid))
		wantExit = uint32(windows.STATUS_CONTROL_C_EXIT)
	default:
		t.Fatal(fmt.Errorf("unknown interruption method %q", method))
	}
	if err != nil {
		t.Fatal(err)
	}
	var exit *exec.ExitError
	if err := <-done; !errors.As(err, &exit) || ctx.Err() != nil || uint32(exit.ExitCode()) != wantExit {
		t.Fatalf("expected installer exit %#x after %s, got %v", wantExit, method, err)
	}
	if !stageHasEntries(data) {
		t.Fatal("interruption did not leave a populated stage")
	}
	t.Logf("Installer stopped with %s during extraction: %s", method, exit)
}

func verifyStageObservation(t *testing.T) {
	data := privateWorkbookParent(t)
	work := filepath.Join(data, scratchName, transactionWorkName)
	generations := filepath.Join(work, ".stage-generations")
	stage := filepath.Join(work, ".stage-extraction")
	if err := os.MkdirAll(filepath.Join(generations, "bin"), 0700); err != nil {
		t.Fatal(err)
	}
	if err := os.Mkdir(stage, 0700); err != nil {
		t.Fatal(err)
	}
	saved := state{
		GenerationsTemp: filepath.Base(generations),
		Stage:           object{Path: filepath.Base(stage)},
		StageTarget:     "qualified-package",
	}
	body, err := json.Marshal(saved)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(data, stateName), body, 0600); err != nil {
		t.Fatal(err)
	}
	if stageHasEntries(data) {
		t.Fatal("observer mistook the generations candidate for archive extraction")
	}
	if err := os.Mkdir(filepath.Join(stage, "bin"), 0700); err != nil {
		t.Fatal(err)
	}
	if !stageHasEntries(data) {
		t.Fatal("observer missed the populated recorded extraction stage")
	}
}

func stageHasEntries(data string) bool {
	// A directory scan can hold an unrelated provisional stage open with no
	// delete sharing and block the installer from publishing it. Read only the
	// recorded extraction stage and allow the installer to replace the journal.
	record := filepath.Join(data, stateName)
	handle, err := openWindowsObject(record, windows.GENERIC_READ, noDeleteShare|windows.FILE_SHARE_DELETE)
	if err != nil {
		return false
	}
	file := os.NewFile(uintptr(handle), record)
	defer file.Close()
	var saved state
	if err := json.NewDecoder(file).Decode(&saved); err != nil || saved.StageTarget == "" ||
		!filepath.IsLocal(saved.Stage.Path) || filepath.Base(saved.Stage.Path) != saved.Stage.Path ||
		!strings.HasPrefix(saved.Stage.Path, ".stage-") {
		return false
	}
	// The package creates its bin directory during extraction.
	bin, err := windows.UTF16PtrFromString(extendedWindowsPath(filepath.Join(data, scratchName, transactionWorkName, saved.Stage.Path, "bin")))
	if err != nil {
		return false
	}
	attributes, err := windows.GetFileAttributes(bin)
	return err == nil && attributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0
}
