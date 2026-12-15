package main

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"os/signal"
	"path/filepath"
	"runtime"
	"slices"
	"strconv"
	"strings"
	"syscall"
)

// Set by the producer after freezing and verifying the package.
var packagePins string

const usage = `GridGrind installer
  install --archive FILE [--data-dir DIR] [--bin-dir DIR]
  uninstall [--data-dir DIR] [--bin-dir DIR]
  --help, -h
  --version
`

type usageError string

func (e usageError) Error() string { return string(e) }

// operationRefusal contains the complete user-facing explanation of a refusal.
type operationRefusal string

func (e operationRefusal) Error() string { return string(e) }

func options(args []string, allowed ...string) (map[string]string, error) {
	out := make(map[string]string)
	for len(args) > 0 {
		flag := args[0]
		valid := false
		for _, option := range allowed {
			if flag == option {
				valid = true
				break
			}
		}
		if !valid || len(args) < 2 || args[1] == "" || strings.HasPrefix(args[1], "--") || out[flag] != "" {
			return nil, usageError(fmt.Sprintf("Invalid installer option %q. Run with --help.", flag))
		}
		out[flag] = args[1]
		args = args[2:]
	}
	return out, nil
}

func verifyCommand(args []string, output io.Writer) error {
	flags, err := options(args, "--archive", "--target", "--version", "--bytes", "--sha256", "--jar-sha256")
	if err != nil {
		return err
	}
	size, err := strconv.ParseInt(flags["--bytes"], 10, 64)
	pins := identity{flags["--target"], flags["--version"], size, flags["--sha256"], flags["--jar-sha256"]}
	if err != nil || flags["--archive"] == "" || !pins.valid() || pins.machine() == 0 {
		return usageError("Verification requires the Windows archive and all five package pins.")
	}
	err = withVerifiedArchive(flags["--archive"], pins, func(file *os.File, _ []byte) error {
		_, err := inspectArchive(file, pins.Bytes, "gridgrind-"+pins.Version, pins.JarSHA, pins.machine())
		return err
	})
	if err != nil {
		return err
	}
	_, err = fmt.Fprintf(output, "Verified GridGrind %s package transport for %s.\n", pins.Version, pins.Target)
	return err
}

func sealedIdentity() (identity, error) {
	var pins identity
	if err := json.Unmarshal([]byte(packagePins), &pins); err != nil || !pins.valid() || pins.Target != hostTarget() {
		return identity{}, fmt.Errorf("installer has no sealed package identity for %s", hostTarget())
	}
	return pins, nil
}

func run(ctx context.Context, args []string, output io.Writer) error {
	if len(args) == 1 {
		switch args[0] {
		case "--help", "-h":
			_, err := io.WriteString(output, usage)
			return err
		case "--version":
			pins, err := sealedIdentity()
			if err != nil {
				return err
			}
			_, err = fmt.Fprintf(output, "GridGrind %s installer for %s.\n", pins.Version, pins.Target)
			return err
		}
	}
	if len(args) == 0 {
		return usageError("Specify install or uninstall. Run with --help.")
	}
	if args[0] == "verify" {
		return verifyCommand(args[1:], output)
	}
	install := args[0] == "install"
	allowed := []string{"--data-dir", "--bin-dir"}
	switch args[0] {
	case "install":
		allowed = append(allowed, "--archive")
	case "uninstall":
	default:
		return usageError("Specify install or uninstall. Run with --help.")
	}
	flags, err := options(args[1:], allowed...)
	if err != nil {
		return err
	}
	for _, flag := range []string{"--data-dir", "--bin-dir"} {
		path := flags[flag]
		if path == "" {
			continue
		}
		if !filepath.IsAbs(path) {
			return usageError(fmt.Sprintf("%s requires an absolute directory path: %q.", flag, path))
		}
		components := strings.FieldsFunc(path, func(r rune) bool { return r == filepath.Separator || r == '/' })
		if slices.Contains(components, "..") {
			return usageError(fmt.Sprintf("%s requires a physical directory path without parent components (..): %q.", flag, path))
		}
	}
	var pins identity
	if install {
		if flags["--archive"] == "" {
			return usageError("Install requires --archive FILE.")
		}
		pins, err = sealedIdentity()
		if err != nil {
			return err
		}
		archive, err := openArchiveSource(flags["--archive"])
		if err != nil {
			return err
		}
		if err := archive.Close(); err != nil {
			return err
		}
	}
	data, bin, err := defaultLocations()
	if err != nil {
		return err
	}
	if flags["--data-dir"] != "" {
		data = filepath.Clean(flags["--data-dir"])
		if runtime.GOOS == "windows" {
			bin = filepath.Join(data, "bin")
		}
	}
	if flags["--bin-dir"] != "" {
		bin = filepath.Clean(flags["--bin-dir"])
	}
	locations := locations{data: data, bin: bin}
	if err := locations.refuseOldState(); err != nil {
		return err
	}
	if err := checkHost(); err != nil {
		return err
	}
	if !install {
		return uninstallRelease(locations, flags["--bin-dir"] != "", output)
	}
	return installRelease(ctx, locations, flags["--archive"], pins, output)
}

// Keep the received signal as the cancellation cause so the command can
// report its numeric exit status without interpreting OS signal text.
type installerSignal syscall.Signal

func (s installerSignal) Error() string {
	switch syscall.Signal(s) {
	case syscall.SIGINT:
		return "SIGINT"
	case syscall.SIGTERM:
		return "SIGTERM"
	}
	return fmt.Sprintf("signal %d", int(s))
}

func main() {
	os.Exit(exitCode(os.Args[1:], os.Stdout, os.Stderr))
}

func exitCode(args []string, output, diagnostics io.Writer) int {
	ctx := context.Background()
	if len(args) > 0 && args[0] == "install" {
		if runtime.GOOS != "windows" {
			// Receiving SIGPIPE makes writes to stdout return EPIPE. Keep it
			// separate from signals that cancel the installation.
			brokenPipe := make(chan os.Signal, 1)
			signal.Notify(brokenPipe, syscall.SIGPIPE)
			defer signal.Stop(brokenPipe)
			signals := make(chan os.Signal, 1)
			signal.Notify(signals, syscall.SIGINT, syscall.SIGTERM)
			defer signal.Stop(signals)
			cancellable, cancel := context.WithCancelCause(ctx)
			defer cancel(nil)
			go func() {
				select {
				case received := <-signals:
					cancel(installerSignal(received.(syscall.Signal)))
				case <-cancellable.Done():
				}
			}()
			ctx = cancellable
		}
		if err := bindInstallerLifetime(); err != nil {
			fmt.Fprintf(diagnostics, "Cannot bind the GridGrind health check to the installer lifetime: %v\n", err)
			return 1
		}
	}
	err := run(ctx, args, output)
	if interrupted, ok := err.(installerSignal); ok {
		fmt.Fprintf(diagnostics, "GridGrind installation interrupted by %s.\n", interrupted)
		return 128 + int(interrupted)
	}
	if err != nil {
		var badUsage usageError
		if errors.As(err, &badUsage) {
			fmt.Fprintln(diagnostics, err)
			return 2
		}
		var reportFailure installReportError
		if errors.As(err, &reportFailure) {
			fmt.Fprintf(diagnostics, "GridGrind completed the installation but could not report the result: %v\n", err)
			return 1
		}
		fmt.Fprintf(diagnostics, "GridGrind operation refused: %v\n", err)
		return 1
	}
	return 0
}
