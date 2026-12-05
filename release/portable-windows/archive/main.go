// The Windows package tool verifies release bytes and installs sealed offline packages.
package main

import (
	"archive/zip"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"flag"
	"fmt"
	"io"
	"os"
	"regexp"

	"gridgrind/windows-archive/internal/installlayout"
	"gridgrind/windows-archive/internal/systemcrt"
)

var (
	digestPattern = regexp.MustCompile(`^[a-f0-9]{64}$`)
)

type identity struct {
	Target     string `json:"target"`
	Version    string `json:"version"`
	Bytes      int64  `json:"bytes"`
	ArchiveSHA string `json:"archiveSha256"`
	JarSHA     string `json:"jarSha256"`
}

// Supplied by the package producer after the archive has been frozen.
var packagePins string

// Only sealed desktop qualification builds accept an archive with a zone mark.
var qualifyMarkedArchives string

func (i identity) machine() uint16 {
	return map[string]uint16{"windows-x64": 0x8664, "windows-arm64": 0xaa64}[i.Target]
}

func (i identity) valid() bool {
	return i.machine() != 0 && installlayout.ValidVersion(i.Version) &&
		i.Bytes >= endSize && i.Bytes <= maxArchive && digestPattern.MatchString(i.ArchiveSHA) && digestPattern.MatchString(i.JarSHA)
}

func withVerifiedFile(name string, pins identity, use func(*zip.Reader) error) error {
	return withQualifiedSource(name, pins, false, func(archive *zip.Reader, _ []byte) error { return use(archive) })
}

func withQualifiedSource(name string, pins identity, marked bool, use func(*zip.Reader, []byte) error) error {
	input, err := openArchiveSource(name)
	if err != nil {
		return err
	}
	defer input.Close()
	zone, held, err := readArchiveZone(input, marked)
	if err != nil {
		return err
	}
	if held != nil {
		defer held.Close()
	}
	info, err := input.Stat()
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() || info.Size() != pins.Bytes {
		return fmt.Errorf("archive must be a regular file of %d bytes", pins.Bytes)
	}

	frozen, err := newFrozenArchive()
	if err != nil {
		return err
	}
	defer frozen.Close()

	hash := sha256.New()
	n, err := io.Copy(io.MultiWriter(frozen, hash), io.LimitReader(input, pins.Bytes+1))
	if err != nil {
		return err
	}
	if n != pins.Bytes || hex.EncodeToString(hash.Sum(nil)) != pins.ArchiveSHA {
		return fmt.Errorf("archive length or SHA-256 differs")
	}
	archive, err := inspectArchive(frozen, pins.Bytes, "gridgrind-"+pins.Version, pins.JarSHA, pins.machine())
	if err != nil {
		return err
	}
	if err := recheckArchiveZone(input, len(zone)); err != nil {
		return err
	}
	return use(archive, zone)
}

func run(args []string, output io.Writer) error {
	if len(args) > 0 {
		switch args[0] {
		case "install":
			return runInstall(args[1:], output)
		case "uninstall":
			return runUninstall(args[1:], output)
		}
	}
	flags := flag.NewFlagSet("verify-windows-archive", flag.ContinueOnError)
	flags.SetOutput(output)
	name := flags.String("archive", "", "path to the GridGrind Windows ZIP")
	target := flags.String("target", "", "windows-x64 or windows-arm64")
	version := flags.String("version", "", "version from the retained release")
	size := flags.Int64("bytes", 0, "expected ZIP length")
	archiveSHA := flags.String("sha256", "", "expected ZIP SHA-256")
	jarSHA := flags.String("jar-sha256", "", "expected retained JAR SHA-256")
	if err := flags.Parse(args); err != nil {
		return err
	}
	pins := identity{*target, *version, *size, *archiveSHA, *jarSHA}
	if flags.NArg() != 0 || *name == "" || !pins.valid() {
		return fmt.Errorf("expected an archive, Windows target, version, length and lowercase ZIP and JAR SHA-256 digests")
	}
	if err := withVerifiedFile(*name, pins, func(*zip.Reader) error { return nil }); err != nil {
		return err
	}
	_, err := fmt.Fprintf(output, "Verified GridGrind %s package transport for %s.\n", *version, *target)
	return err
}

func runUninstall(args []string, output io.Writer) error {
	flags := flag.NewFlagSet("uninstall", flag.ContinueOnError)
	flags.SetOutput(output)
	directory := flags.String("install-dir", "", "private local NTFS installation parent (defaults to LocalAppData)")
	if err := flags.Parse(args); err != nil {
		return err
	}
	if flags.NArg() != 0 {
		return fmt.Errorf("uninstall accepts only -install-dir")
	}
	if err := uninstallPackage(*directory); err != nil {
		return err
	}
	_, err := fmt.Fprintln(output, "GridGrind is uninstalled.")
	return err
}

func runInstall(args []string, output io.Writer) error {
	flags := flag.NewFlagSet("install", flag.ContinueOnError)
	flags.SetOutput(output)
	name := flags.String("archive", "", "path to the sealed offline Windows ZIP")
	directory := flags.String("install-dir", "", "existing private local NTFS parent (defaults to LocalAppData)")
	if err := flags.Parse(args); err != nil {
		return err
	}
	var pins identity
	if err := json.Unmarshal([]byte(packagePins), &pins); err != nil || !pins.valid() {
		return fmt.Errorf("installer has no sealed Windows package identity")
	}
	if flags.NArg() != 0 || *name == "" {
		return fmt.Errorf("expected -archive and optional -install-dir")
	}
	if err := systemcrt.Check(); err != nil {
		return err
	}
	return withQualifiedSource(*name, pins, qualifyMarkedArchives == "yes", func(archive *zip.Reader, zone []byte) error {
		installed, err := installPackageWithProvenance(*directory, pins, archive, zone)
		if err != nil {
			return err
		}
		_, err = fmt.Fprintln(output, installed)
		return err
	})
}

func main() {
	if err := run(os.Args[1:], os.Stdout); err != nil && err != flag.ErrHelp {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
