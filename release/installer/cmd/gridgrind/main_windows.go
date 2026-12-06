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
	"unicode/utf8"
	"unsafe"

	"golang.org/x/sys/windows"
	"gridgrind/installer/internal/installlayout"
	"gridgrind/installer/internal/launcherargs"
	"gridgrind/installer/internal/systemcrt"
)

func launch(home string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
	if err := systemcrt.Check(); err != nil {
		return err
	}
	java := filepath.Join(home, "runtime", "bin", "java.exe")
	jar := filepath.Join(home, "lib", "gridgrind.jar")
	javaArguments := append([]string{"-jar", jar}, arguments...)
	if err := launcherargs.Check(javaArguments...); err != nil {
		return err
	}
	return runChild(java, javaArguments, input, output, diagnostics)
}

func dispatch(home string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
	// The active package's direct launcher owns the runtime prerequisite.
	return runChild(filepath.Join(home, "bin", installlayout.Launcher), arguments, input, output, diagnostics)
}

func runChild(executable string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
	command := exec.Command(executable, arguments...)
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

func openOrdinary(path string, directory bool, sharing uint32) (*os.File, error) {
	name := path
	switch {
	case strings.HasPrefix(path, `\\?\`):
	case strings.HasPrefix(path, `\\`):
		name = `\\?\UNC\` + path[2:]
	default:
		name = `\\?\` + path
	}
	pointer, err := windows.UTF16PtrFromString(name)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(pointer, windows.GENERIC_READ, sharing, nil, windows.OPEN_EXISTING,
		windows.FILE_FLAG_BACKUP_SEMANTICS|windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	if err != nil {
		return nil, err
	}
	var info windows.ByHandleFileInformation
	if err := windows.GetFileInformationByHandle(handle, &info); err != nil {
		windows.CloseHandle(handle)
		return nil, err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 ||
		(info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0) != directory {
		windows.CloseHandle(handle)
		return nil, fmt.Errorf("GridGrind installation entry is not ordinary: %q", path)
	}
	return os.NewFile(uintptr(handle), path), nil
}

func readControl(path string, limit int64) (string, error) {
	input, err := openOrdinary(path, false, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
	if err != nil {
		return "", err
	}
	defer input.Close()
	data, err := io.ReadAll(io.LimitReader(input, limit+1))
	if err != nil {
		return "", err
	}
	value, terminated := strings.CutSuffix(string(data), "\n")
	if len(data) > int(limit) || !utf8.Valid(data) || !terminated || value == "" || strings.ContainsAny(value, "\r\n\x00") {
		return "", fmt.Errorf("GridGrind installation record is invalid at %q", path)
	}
	return value, nil
}

func checkPortableHome(home string) error {
	for _, path := range []string{
		home,
		filepath.Join(home, "runtime"),
		filepath.Join(home, "runtime", "bin"),
		filepath.Join(home, "lib"),
	} {
		dir, err := openOrdinary(path, true, windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE)
		if err != nil {
			return &os.PathError{Op: "open GridGrind directory", Path: path, Err: err}
		}
		dir.Close()
	}
	for _, path := range []string{filepath.Join(home, "runtime", "bin", "java.exe"), filepath.Join(home, "lib", "gridgrind.jar")} {
		file, err := openOrdinary(path, false, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
		if err != nil {
			return &os.PathError{Op: "open GridGrind file", Path: path, Err: err}
		}
		file.Close()
	}
	return nil
}

func installedHome(executable string) (string, *os.File, error) {
	bin := filepath.Dir(executable)
	data, err := readControl(filepath.Join(bin, installlayout.Binding), 4*32767)
	if errors.Is(err, os.ErrNotExist) {
		home := filepath.Dir(bin)
		return home, nil, checkPortableHome(home)
	}
	if err != nil {
		return "", nil, err
	}
	volume := filepath.VolumeName(data)
	if !filepath.IsAbs(data) || filepath.Clean(data) != data || len(volume) != 2 || len(data) <= 3 {
		return "", nil, errors.New("GridGrind installation directory is invalid")
	}
	generations := filepath.Join(data, installlayout.Generations)
	for _, path := range []string{data, generations} {
		dir, err := openOrdinary(path, true, windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE)
		if err != nil {
			return "", nil, err
		}
		defer dir.Close()
	}
	active := filepath.Join(data, installlayout.Active)
	name, err := readControl(active, 130)
	if err != nil {
		return "", nil, err
	}
	home, held, err := openGeneration(generations, name)
	if errors.Is(err, os.ErrNotExist) {
		// If another invocation activated and pruned after our read, the
		// current selector can name a different ready generation.
		current, readErr := readControl(active, 130)
		if readErr == nil && current != name {
			home, held, err = openGeneration(generations, current)
		}
	}
	return home, held, err
}

func openGeneration(generations, name string) (string, *os.File, error) {
	if !installlayout.ValidGeneration(name) {
		return "", nil, errors.New("GridGrind installation has no valid active generation")
	}
	home := filepath.Join(generations, name)
	// Keep the directory open without delete sharing until the JVM exits.
	held, err := openOrdinary(home, true, windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE)
	if err != nil {
		return "", nil, err
	}
	bin := filepath.Join(home, "bin")
	directory, err := openOrdinary(bin, true, windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE)
	if err != nil {
		return "", nil, errors.Join(err, held.Close())
	}
	defer directory.Close()
	launcher, err := openOrdinary(filepath.Join(bin, installlayout.Launcher), false, windows.FILE_SHARE_READ|windows.FILE_SHARE_DELETE)
	if err != nil {
		return "", nil, errors.Join(err, held.Close())
	}
	if err := launcher.Close(); err != nil {
		return "", nil, errors.Join(err, held.Close())
	}
	return home, held, nil
}

func main() {
	executable, err := os.Executable()
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	home, generation, err := installedHome(executable)
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	if generation != nil {
		defer generation.Close()
	}
	if err := bindProcessLifetime(); err != nil {
		fmt.Fprintln(os.Stderr, "Cannot bind the GridGrind JVM to the launcher lifetime:", err)
		os.Exit(1)
	}
	// The JVM shares the console and receives interrupts directly. Keep the
	// launcher alive so it can return the child's status after the event.
	interrupts := make(chan os.Signal, 1)
	signal.Notify(interrupts, os.Interrupt)
	if generation == nil {
		err = launch(home, os.Args[1:], os.Stdin, os.Stdout, os.Stderr)
	} else {
		err = dispatch(home, os.Args[1:], os.Stdin, os.Stdout, os.Stderr)
	}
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
