package main

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"runtime"
	"slices"
	"strconv"
	"strings"

	"gridgrind/installer/internal/systemcrt"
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

func run(args []string, output io.Writer) error {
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
	if runtime.GOOS == "windows" {
		if err := systemcrt.Check(); err != nil {
			return err
		}
	}
	return installRelease(locations, flags["--archive"], pins, output)
}

func main() {
	if err := run(os.Args[1:], os.Stdout); err != nil {
		var badUsage usageError
		if errors.As(err, &badUsage) {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(2)
		}
		fmt.Fprintf(os.Stderr, "GridGrind operation refused: %v\n", err)
		os.Exit(1)
	}
}
