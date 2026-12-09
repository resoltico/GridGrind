package main

import (
	"archive/tar"
	"archive/zip"
	"bytes"
	"compress/gzip"
	"crypto/sha256"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"runtime"
	"strings"

	"gridgrind/installer/internal/installlayout"
)

type identity struct {
	Target     string `json:"target"`
	Version    string `json:"version"`
	Bytes      int64  `json:"bytes"`
	ArchiveSHA string `json:"archiveSha256"`
	JarSHA     string `json:"jarSha256"`
}

var digestPattern = regexp.MustCompile(`^[a-f0-9]{64}$`)

func (i identity) valid() bool {
	switch i.Target {
	case "macos-arm64", "linux-x64", "linux-arm64", "windows-x64", "windows-arm64":
	default:
		return false
	}
	return installlayout.ValidVersion(i.Version) && i.Bytes > 0 && i.Bytes <= maxArchive &&
		digestPattern.MatchString(i.ArchiveSHA) && digestPattern.MatchString(i.JarSHA)
}

func (i identity) machine() uint16 {
	return map[string]uint16{"windows-x64": 0x8664, "windows-arm64": 0xaa64}[i.Target]
}

func hostTarget() string {
	system := runtime.GOOS
	if system == "darwin" {
		system = "macos"
	}
	arch := runtime.GOARCH
	if arch == "amd64" {
		arch = "x64"
	}
	return system + "-" + arch
}

func withVerifiedArchive(name string, pins identity, use func(*os.File, []byte) error) (result error) {
	input, err := openArchiveSource(name)
	if err != nil {
		return err
	}
	defer func() {
		if input != nil {
			result = errors.Join(result, input.Close())
		}
	}()
	info, err := input.Stat()
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() || info.Size() != pins.Bytes {
		return fmt.Errorf("archive must be a regular file of %d bytes", pins.Bytes)
	}
	mark, err := readArchiveMark(input)
	if err != nil {
		return err
	}
	frozen, err := newFrozenArchive()
	if err != nil {
		return fmt.Errorf("prepare private archive storage: %w", err)
	}
	defer func() {
		if closeErr := frozen.Close(); closeErr != nil {
			result = errors.Join(result, closeErr)
		}
	}()
	hash := sha256.New()
	size, err := io.Copy(io.MultiWriter(frozen, hash), io.LimitReader(input, pins.Bytes+1))
	if err != nil {
		return err
	}
	if size != pins.Bytes || hex.EncodeToString(hash.Sum(nil)) != pins.ArchiveSHA {
		return fmt.Errorf("archive length or SHA-256 differs from this installer")
	}
	currentMark, err := readArchiveMark(input)
	if err != nil {
		return err
	}
	if !bytes.Equal(mark, currentMark) {
		return fmt.Errorf("archive provenance changed during verification")
	}
	closeErr := input.Close()
	input = nil
	if closeErr != nil {
		return closeErr
	}
	if _, err := frozen.Seek(0, io.SeekStart); err != nil {
		return err
	}
	return use(frozen, mark)
}

type extractor struct {
	root      *os.Root
	prefix    string
	members   map[string]bool
	remaining int64
	mark      []byte
}

func (e *extractor) member(name string, directory bool, mode os.FileMode, bytes int64, source io.Reader) error {
	name = strings.TrimSuffix(name, "/")
	parts := strings.Split(name, "/")
	if len(e.members) >= maxMembers || len(name) > 1024 || len(parts) > 32 || parts[0] != e.prefix {
		return fmt.Errorf("invalid archive path or too many entries: %q", name)
	}
	for _, part := range parts {
		if !component.MatchString(part) || part == "." || part == ".." {
			return fmt.Errorf("unsafe archive entry %q", name)
		}
	}
	if runtime.GOOS == "windows" {
		original := name
		if directory {
			original += "/"
		}
		if _, err := memberName(original, e.prefix, directory); err != nil {
			return err
		}
	}
	key := strings.ToUpper(name)
	if _, exists := e.members[key]; exists {
		return fmt.Errorf("duplicate archive entry %q", name)
	}
	if len(parts) == 1 {
		if !directory || bytes != 0 {
			return fmt.Errorf("archive root must be a directory")
		}
		e.members[key] = true
		return nil
	}
	if !e.members[strings.ToUpper(strings.Join(parts[:len(parts)-1], "/"))] {
		return fmt.Errorf("missing archive parent for %q", name)
	}
	relative := filepath.Join(parts[1:]...)
	if bytes < 0 || bytes > e.remaining || (directory && bytes != 0) {
		return fmt.Errorf("archive expansion exceeds its limit at %q", name)
	}
	e.remaining -= bytes
	e.members[key] = directory
	if directory {
		return e.root.Mkdir(relative, 0755)
	}
	if mode&0111 != 0 {
		mode = 0755
	} else {
		mode = 0644
	}
	destination, err := e.root.OpenFile(relative, os.O_WRONLY|os.O_CREATE|os.O_EXCL, mode)
	if err != nil {
		return err
	}
	_, copyErr := io.CopyN(destination, source, bytes)
	closeErr := destination.Close()
	if copyErr != nil {
		return copyErr
	}
	if closeErr != nil {
		return closeErr
	}
	if !executableMaterial(relative) {
		return nil
	}
	return applyArchiveMark(filepath.Join(e.root.Name(), relative), e.mark)
}

// executableMaterial reports whether Windows can run or load the package file, so it keeps the
// archive's download provenance.
func executableMaterial(path string) bool {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".exe", ".dll", ".jar", ".cmd":
		return true
	default:
		return false
	}
}

func (e *extractor) tar(file *os.File) error {
	in, err := gzip.NewReader(file)
	if err != nil {
		return err
	}
	defer in.Close()
	// Include one header and at most one block of padding per member,
	// plus the record padding written by the package producer.
	const tarOverhead = maxMembers*1024 + 10240
	stream := &io.LimitedReader{R: in, N: maxArchive + tarOverhead + 1}
	reader := tar.NewReader(stream)
	for {
		header, err := reader.Next()
		if err == io.EOF {
			// Finish reading the bounded gzip stream to verify its trailer.
			if _, err := io.Copy(io.Discard, stream); err != nil {
				return err
			}
			if stream.N == 0 {
				return fmt.Errorf("archive expansion exceeds its limit")
			}
			return nil
		}
		if err != nil {
			return err
		}
		if header.Typeflag != tar.TypeReg && header.Typeflag != tar.TypeDir {
			return fmt.Errorf("unsupported archive entry type: %q", header.Name)
		}
		if err := e.member(header.Name, header.Typeflag == tar.TypeDir, os.FileMode(header.Mode), header.Size, reader); err != nil {
			return err
		}
	}
}

func (e *extractor) zip(file *os.File, size int64) error {
	_, _, count, err := directoryEnvelope(file, size)
	if err != nil {
		return err
	}
	archive, err := zip.NewReader(file, size)
	if err != nil {
		return err
	}
	if len(archive.File) != count {
		return fmt.Errorf("ZIP directory entry count differs")
	}
	for _, member := range archive.File {
		mode := member.Mode()
		if !mode.IsRegular() && !mode.IsDir() || member.UncompressedSize64 > maxArchive {
			return fmt.Errorf("unsupported archive entry: %q", member.Name)
		}
		input, err := member.Open()
		if err != nil {
			return err
		}
		err = e.member(member.Name, mode.IsDir(), mode, int64(member.UncompressedSize64), input)
		if err == nil {
			// Confirm EOF, including archive/zip's end-of-member CRC check.
			var extra [1]byte
			if count, readErr := input.Read(extra[:]); count != 0 || readErr != io.EOF {
				err = fmt.Errorf("invalid ZIP member %q: %v", member.Name, readErr)
			}
		}
		input.Close()
		if err != nil {
			return err
		}
	}
	return nil
}

func extractArchive(file *os.File, pins identity, destination string, mark []byte) error {
	root, err := os.OpenRoot(destination)
	if err != nil {
		return err
	}
	defer root.Close()
	extract := extractor{root: root, prefix: "gridgrind-" + pins.Version, members: make(map[string]bool), remaining: maxArchive, mark: mark}
	if pins.machine() == 0 {
		err = extract.tar(file)
	} else {
		err = extract.zip(file, pins.Bytes)
	}
	if err != nil {
		return err
	}
	jar, err := root.Open(filepath.Join("lib", "gridgrind.jar"))
	if err != nil {
		return fmt.Errorf("open retained JAR: %w", err)
	}
	defer jar.Close()
	hash := sha256.New()
	if _, err := io.Copy(hash, jar); err != nil {
		return err
	}
	if hex.EncodeToString(hash.Sum(nil)) != pins.JarSHA {
		return fmt.Errorf("retained JAR SHA-256 differs")
	}
	return nil
}
