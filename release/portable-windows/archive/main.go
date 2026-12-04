// The Windows package verifier checks release bytes without installing them.
package main

import (
	"crypto/sha256"
	"encoding/hex"
	"flag"
	"fmt"
	"io"
	"os"
	"regexp"
)

var (
	versionPattern = regexp.MustCompile(`^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?$`)
	digestPattern  = regexp.MustCompile(`^[a-f0-9]{64}$`)
)

func verifyFile(name string, size int64, version, archiveSHA, jarSHA string, machine uint16) error {
	input, err := os.Open(name)
	if err != nil {
		return err
	}
	defer input.Close()
	info, err := input.Stat()
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() || info.Size() != size {
		return fmt.Errorf("archive must be a regular file of %d bytes", size)
	}

	frozen, err := os.CreateTemp("", "gridgrind-windows-archive-*")
	if err != nil {
		return err
	}
	defer os.Remove(frozen.Name())
	defer frozen.Close()

	hash := sha256.New()
	n, err := io.Copy(io.MultiWriter(frozen, hash), io.LimitReader(input, size+1))
	if err != nil {
		return err
	}
	if n != size || hex.EncodeToString(hash.Sum(nil)) != archiveSHA {
		return fmt.Errorf("archive length or SHA-256 differs")
	}
	return verifyArchive(frozen, size, "gridgrind-"+version, jarSHA, machine)
}

func run(args []string, output io.Writer) error {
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
	machine := map[string]uint16{"windows-x64": 0x8664, "windows-arm64": 0xaa64}[*target]
	if flags.NArg() != 0 || *name == "" || machine == 0 || len(*version) > 64 || !versionPattern.MatchString(*version) ||
		*size < endSize || *size > maxArchive || !digestPattern.MatchString(*archiveSHA) || !digestPattern.MatchString(*jarSHA) {
		return fmt.Errorf("expected an archive, Windows target, version, length and lowercase ZIP and JAR SHA-256 digests")
	}
	if err := verifyFile(*name, *size, *version, *archiveSHA, *jarSHA, machine); err != nil {
		return err
	}
	_, err := fmt.Fprintf(output, "Verified GridGrind %s package transport for %s.\n", *version, *target)
	return err
}

func main() {
	if err := run(os.Args[1:], os.Stdout); err != nil && err != flag.ErrHelp {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
