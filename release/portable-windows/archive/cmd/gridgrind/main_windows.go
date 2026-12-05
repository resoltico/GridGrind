// GridGrind's native Windows launcher runs the JVM alongside its installed JAR.
package main

import (
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"strings"
	"unsafe"

	"golang.org/x/sys/windows"
	"gridgrind/windows-archive/internal/installlayout"
	"gridgrind/windows-archive/internal/systemcrt"
)

func launch(home string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
	if err := systemcrt.Check(); err != nil {
		return err
	}
	java := filepath.Join(home, "runtime", "bin", "java.exe")
	jar := filepath.Join(home, "lib", "gridgrind.jar")
	command := exec.Command(java, append([]string{"-jar", jar}, arguments...)...)
	command.Stdin, command.Stdout, command.Stderr = input, output, diagnostics
	return command.Run()
}

func bindProcessLifetime() error {
	job, err := windows.CreateJobObject(nil, nil)
	if err != nil {
		return err
	}
	var limits windows.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
	limits.BasicLimitInformation.LimitFlags = windows.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
	_, err = windows.SetInformationJobObject(job, windows.JobObjectExtendedLimitInformation,
		uintptr(unsafe.Pointer(&limits)), uint32(unsafe.Sizeof(limits)))
	if err == nil {
		err = windows.AssignProcessToJobObject(job, windows.CurrentProcess())
	}
	if err != nil {
		return errors.Join(err, windows.CloseHandle(job))
	}
	// This anonymous, non-inheritable handle belongs to the dispatcher process
	// until it exits. Windows closes it even on forced termination. Assigning
	// the dispatcher before creating Java puts the child in the job at creation.
	return nil
}

func ordinary(path string, directory bool) error {
	name, err := windows.UTF16PtrFromString(path)
	if err != nil {
		return err
	}
	attributes, err := windows.GetFileAttributes(name)
	if err != nil {
		return err
	}
	if attributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 ||
		(attributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0) != directory {
		return fmt.Errorf("GridGrind installation entry is not ordinary: %q", path)
	}
	return nil
}

func installedHome(executable string) (string, error) {
	parent := filepath.Dir(executable)
	home := filepath.Dir(parent)
	if filepath.Base(parent) == "bin" && filepath.Base(filepath.Dir(home)) == installlayout.Generations &&
		filepath.Base(filepath.Dir(filepath.Dir(home))) == installlayout.State {
		return home, nil
	}
	state := filepath.Join(parent, installlayout.State)
	if err := ordinary(state, true); err != nil {
		return "", err
	}
	selector := filepath.Join(state, installlayout.Active)
	if err := ordinary(selector, false); err != nil {
		return "", err
	}
	input, err := os.Open(selector)
	if err != nil {
		return "", err
	}
	defer input.Close()
	data, err := io.ReadAll(io.LimitReader(input, 128))
	if err != nil {
		return "", err
	}
	name, ok := strings.CutSuffix(string(data), "\n")
	version, prefix := strings.CutPrefix(name, "gridgrind-")
	if !ok || !prefix || !installlayout.ValidVersion(version) {
		return "", fmt.Errorf("GridGrind installation has no valid active generation")
	}
	generations := filepath.Join(state, installlayout.Generations)
	home = filepath.Join(generations, name)
	for _, directory := range []string{generations, home, filepath.Join(home, "runtime"),
		filepath.Join(home, "runtime", "bin"), filepath.Join(home, "lib")} {
		if err := ordinary(directory, true); err != nil {
			return "", err
		}
	}
	for _, file := range []string{filepath.Join(home, "runtime", "bin", "java.exe"), filepath.Join(home, "lib", "gridgrind.jar")} {
		if err := ordinary(file, false); err != nil {
			return "", err
		}
	}
	return home, nil
}

func main() {
	executable, err := os.Executable()
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	home, err := installedHome(executable)
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	if err := bindProcessLifetime(); err != nil {
		fmt.Fprintln(os.Stderr, "Cannot bind the GridGrind JVM to the launcher lifetime:", err)
		os.Exit(1)
	}
	// The JVM shares the console and receives interrupts directly. Keep the
	// launcher alive so it can return the child's status after the event.
	interrupts := make(chan os.Signal, 1)
	signal.Notify(interrupts, os.Interrupt)
	err = launch(home, os.Args[1:], os.Stdin, os.Stdout, os.Stderr)
	signal.Stop(interrupts)
	var failed *exec.ExitError
	switch {
	case errors.As(err, &failed):
		os.Exit(failed.ExitCode())
	case err != nil:
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
