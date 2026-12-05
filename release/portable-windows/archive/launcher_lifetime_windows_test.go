package main

import (
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
	"time"
	"unsafe"

	"golang.org/x/sys/windows"
)

func verifyLauncherOwnsJVM(t *testing.T, launcher, home string) {
	t.Helper()
	command := exec.Command(launcher, "doctor", "--request", "-")
	command.Dir = t.TempDir()
	log, err := os.Create(filepath.Join(command.Dir, "diagnostics.txt"))
	if err != nil {
		t.Fatal(err)
	}
	defer log.Close()
	command.Stderr = log
	input, err := command.StdinPipe()
	if err != nil {
		t.Fatal(err)
	}
	defer input.Close()
	if err := command.Start(); err != nil {
		t.Fatal(err)
	}
	defer func() {
		if command.ProcessState == nil {
			_ = command.Process.Kill()
			_ = command.Wait()
		}
	}()
	expected := filepath.Join(home, "runtime", "bin", "java.exe")
	deadline := time.After(15 * time.Second)
	poll := time.NewTicker(30 * time.Millisecond)
	defer poll.Stop()
	for {
		select {
		case <-deadline:
			message, err := os.ReadFile(log.Name())
			t.Fatalf("private Java was not observed beneath the launcher\n%s (%v)", message, err)
		case <-poll.C:
			child, err := observedJavaChild(uint32(command.Process.Pid), expected)
			if err != nil {
				t.Fatal(err)
			}
			if child != 0 {
				waitForForcedLauncherExit(t, command, child)
				return
			}
		}
	}
}

func observedJavaChild(parent uint32, expected string) (windows.Handle, error) {
	snapshot, err := windows.CreateToolhelp32Snapshot(windows.TH32CS_SNAPPROCESS, 0)
	if err != nil {
		return 0, err
	}
	defer windows.CloseHandle(snapshot)
	var entry windows.ProcessEntry32
	entry.Size = uint32(unsafe.Sizeof(entry))
	for err = windows.Process32First(snapshot, &entry); err == nil; err = windows.Process32Next(snapshot, &entry) {
		if entry.ParentProcessID != parent || !strings.EqualFold(windows.UTF16ToString(entry.ExeFile[:]), "java.exe") {
			continue
		}
		child, err := windows.OpenProcess(windows.PROCESS_QUERY_LIMITED_INFORMATION|windows.SYNCHRONIZE|windows.PROCESS_TERMINATE, false, entry.ProcessID)
		if err != nil {
			return 0, err
		}
		name := make([]uint16, 32768)
		length := uint32(len(name))
		err = windows.QueryFullProcessImageName(child, 0, &name[0], &length)
		if err != nil || !strings.EqualFold(windows.UTF16ToString(name[:length]), expected) {
			windows.CloseHandle(child)
			return 0, fmt.Errorf("unexpected Java child image %q: %v", windows.UTF16ToString(name[:length]), err)
		}
		return child, nil
	}
	if errors.Is(err, windows.ERROR_NO_MORE_FILES) {
		return 0, nil
	}
	return 0, err
}

func waitForForcedLauncherExit(t *testing.T, command *exec.Cmd, child windows.Handle) {
	t.Helper()
	defer windows.CloseHandle(child)
	if err := command.Process.Kill(); err != nil {
		_ = windows.TerminateProcess(child, 1)
		t.Fatal(err)
	}
	status, err := windows.WaitForSingleObject(child, 5000)
	if err != nil || status != windows.WAIT_OBJECT_0 {
		_ = windows.TerminateProcess(child, 1)
		t.Fatalf("the identified private JVM survived forced launcher exit: wait=%d (%v)", status, err)
	}
	var failed *exec.ExitError
	if err := command.Wait(); !errors.As(err, &failed) {
		t.Fatalf("launcher did not report forced process termination: %v", err)
	}
}
