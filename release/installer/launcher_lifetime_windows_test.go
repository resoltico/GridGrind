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
	launcherImage := filepath.Join(home, "bin", "gridgrind.exe")
	javaImage := filepath.Join(home, "runtime", "bin", "java.exe")
	var direct windows.Handle
	var directPID uint32
	defer func() {
		if direct != 0 {
			windows.CloseHandle(direct)
		}
	}()
	deadline := time.After(15 * time.Second)
	poll := time.NewTicker(30 * time.Millisecond)
	defer poll.Stop()
	for {
		select {
		case <-deadline:
			message, err := os.ReadFile(log.Name())
			t.Fatalf("private Java was not observed beneath the launcher\n%s (%v)", message, err)
		case <-poll.C:
			if direct == 0 {
				direct, directPID, err = observedChild(uint32(command.Process.Pid), launcherImage)
				if err != nil {
					t.Fatal(err)
				}
				if direct == 0 {
					continue
				}
			}
			java, _, err := observedChild(directPID, javaImage)
			if err != nil {
				t.Fatal(err)
			}
			if java != 0 {
				defer windows.CloseHandle(java)
				waitForForcedLauncherExit(t, command, direct, java)
				return
			}
		}
	}
}

func observedChild(parent uint32, expected string) (windows.Handle, uint32, error) {
	snapshot, err := windows.CreateToolhelp32Snapshot(windows.TH32CS_SNAPPROCESS, 0)
	if err != nil {
		return 0, 0, err
	}
	defer windows.CloseHandle(snapshot)
	var entry windows.ProcessEntry32
	entry.Size = uint32(unsafe.Sizeof(entry))
	for err = windows.Process32First(snapshot, &entry); err == nil; err = windows.Process32Next(snapshot, &entry) {
		if entry.ParentProcessID != parent || !strings.EqualFold(windows.UTF16ToString(entry.ExeFile[:]), filepath.Base(expected)) {
			continue
		}
		child, err := windows.OpenProcess(windows.PROCESS_QUERY_LIMITED_INFORMATION|windows.SYNCHRONIZE|windows.PROCESS_TERMINATE, false, entry.ProcessID)
		if err != nil {
			return 0, 0, err
		}
		name := make([]uint16, 32768)
		length := uint32(len(name))
		err = windows.QueryFullProcessImageName(child, 0, &name[0], &length)
		if err != nil || !strings.EqualFold(windows.UTF16ToString(name[:length]), expected) {
			windows.CloseHandle(child)
			return 0, 0, fmt.Errorf("unexpected child image %q, want %q: %v", windows.UTF16ToString(name[:length]), expected, err)
		}
		return child, entry.ProcessID, nil
	}
	if errors.Is(err, windows.ERROR_NO_MORE_FILES) {
		return 0, 0, nil
	}
	return 0, 0, err
}

func waitForForcedLauncherExit(t *testing.T, command *exec.Cmd, descendants ...windows.Handle) {
	t.Helper()
	defer func() {
		for _, descendant := range descendants {
			_ = windows.TerminateProcess(descendant, 1)
		}
	}()
	if err := command.Process.Kill(); err != nil {
		t.Fatal(err)
	}
	for i, descendant := range descendants {
		status, err := windows.WaitForSingleObject(descendant, 5000)
		if err != nil || status != windows.WAIT_OBJECT_0 {
			t.Errorf("descendant %d survived forced launcher exit: wait=%d (%v)", i+1, status, err)
		}
	}
	var failed *exec.ExitError
	if err := command.Wait(); !errors.As(err, &failed) {
		t.Fatalf("launcher did not report forced process termination: %v", err)
	}
}

func TestInstallerHealthCheckLifetime(t *testing.T) {
	switch os.Getenv("GRIDGRIND_INSTALLER_JOB_TEST") {
	case "health-check":
		time.Sleep(time.Minute)
		return
	case "installer":
		if err := bindInstallerLifetime(); err != nil {
			t.Fatal(err)
		}
		child := exec.Command(os.Args[0], "-test.run=^TestInstallerHealthCheckLifetime$")
		child.Env = append(os.Environ(), "GRIDGRIND_INSTALLER_JOB_TEST=health-check")
		if err := child.Run(); err != nil {
			t.Fatal(err)
		}
		return
	}

	image, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	installer := exec.Command(image, "-test.run=^TestInstallerHealthCheckLifetime$")
	installer.Env = append(os.Environ(), "GRIDGRIND_INSTALLER_JOB_TEST=installer")
	log, err := os.Create(filepath.Join(t.TempDir(), "installer.log"))
	if err != nil {
		t.Fatal(err)
	}
	defer log.Close()
	installer.Stdout, installer.Stderr = log, log
	if err := installer.Start(); err != nil {
		t.Fatal(err)
	}
	defer func() {
		if installer.ProcessState == nil {
			_ = installer.Process.Kill()
			_ = installer.Wait()
		}
	}()
	for deadline := time.Now().Add(10 * time.Second); time.Now().Before(deadline); time.Sleep(30 * time.Millisecond) {
		child, _, err := observedChild(uint32(installer.Process.Pid), image)
		if err != nil {
			t.Fatal(err)
		}
		if child != 0 {
			defer windows.CloseHandle(child)
			waitForForcedLauncherExit(t, installer, child)
			return
		}
	}
	diagnostics, _ := os.ReadFile(log.Name())
	t.Fatalf("the installer's health-check child was not observed\n%s", diagnostics)
}
