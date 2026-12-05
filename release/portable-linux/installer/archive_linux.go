package main

import (
	"archive/tar"
	"bufio"
	"compress/gzip"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"regexp"
	"slices"
	"strings"
)

const (
	maxArchive    = 1 << 30
	maxEntries    = 4096
	maxManifest   = 2 << 20
	packageSchema = "gridgrind-portable-linux-1"
)

var component = regexp.MustCompile(`^[A-Za-z0-9_+.-]+$`)

type entry struct {
	Directory bool   `json:"directory,omitempty"`
	Mode      uint32 `json:"mode"`
	Bytes     int64  `json:"bytes,omitempty"`
	SHA256    string `json:"sha256,omitempty"`
}

type packageIdentity struct {
	Version        string `json:"version"`
	Target         string `json:"target"`
	Archive        string `json:"archive"`
	ArchiveSHA256  string `json:"archiveSha256"`
	ArchiveBytes   int64  `json:"archiveBytes"`
	ManifestSHA256 string `json:"manifestSha256"`
	JarSHA256      string `json:"jarSha256"`
}

func freezeArchive(source, destination string, pins packageIdentity) (*os.File, error) {
	absolute, err := filepath.Abs(source)
	if err != nil {
		return nil, err
	}
	parent, mount, err := openIntakeDirectory(filepath.Dir(absolute))
	if err != nil {
		return nil, fmt.Errorf("archive input: %w", err)
	}
	defer parent.Close()
	input, err := openOrdinaryAt(int(parent.Fd()), filepath.Base(absolute))
	if err != nil {
		return nil, err
	}
	defer input.Close()
	if id, err := mountID(int(input.Fd())); err != nil || id != mount {
		return nil, fmt.Errorf("archive input crosses its qualified directory mount")
	}
	output, err := os.OpenFile(destination, os.O_CREATE|os.O_EXCL|os.O_RDWR, 0600)
	if err != nil {
		return nil, err
	}
	success := false
	defer func() {
		if !success {
			output.Close()
		}
	}()
	hash := sha256.New()
	n, err := io.Copy(io.MultiWriter(output, hash), io.LimitReader(input, pins.ArchiveBytes+1))
	if err != nil {
		return nil, err
	}
	if n != pins.ArchiveBytes || hex.EncodeToString(hash.Sum(nil)) != pins.ArchiveSHA256 {
		return nil, fmt.Errorf("archive length or SHA-256 differs from this installer")
	}
	success = true
	return output, nil
}

func archivePart(name string) bool {
	return name != "." && name != ".." && component.MatchString(name)
}

type archiveStream struct {
	reader io.Reader
	read   int64
}

func (s *archiveStream) Read(data []byte) (int, error) {
	n, err := s.reader.Read(data)
	s.read += int64(n)
	return n, err
}

// With no destination, scan every header and body before any extraction. The
// second pass reads the same private file handle and creates ordinary nodes.
func scanArchive(file *os.File, rootName, destination string) error {
	var output *os.Root
	if destination != "" {
		root, err := os.OpenRoot(destination)
		if err != nil {
			return err
		}
		defer root.Close()
		output = root
	}
	if _, err := file.Seek(0, io.SeekStart); err != nil {
		return err
	}
	source := bufio.NewReader(file)
	z, err := gzip.NewReader(source)
	if err != nil {
		return err
	}
	defer z.Close()
	z.Multistream(false)
	stream := &archiveStream{reader: z}
	reader := tar.NewReader(stream)
	directories := make(map[string]bool)
	names := make(map[string]bool)
	var total, records int64
	for {
		header, err := reader.Next()
		if err == io.EOF {
			break
		}
		if err != nil {
			return err
		}
		dir := header.Typeflag == tar.TypeDir
		name := header.Name
		if dir {
			name = strings.TrimSuffix(name, "/")
		}
		parts := strings.Split(name, "/")
		alias := strings.ToLower(name)
		validMode := dir && header.Mode == 0755 && header.Size == 0 ||
			!dir && header.Typeflag == tar.TypeReg && slices.Contains([]int64{0444, 0644, 0755}, header.Mode)
		if header.Format != tar.FormatUSTAR || !filepath.IsLocal(name) || len(name) > 240 || len(parts) > 32 || parts[0] != rootName ||
			slices.ContainsFunc(parts, func(part string) bool { return !archivePart(part) }) ||
			!validMode || header.Linkname != "" || header.Size < 0 ||
			(len(parts) == 1 && !dir) || (len(parts) > 1 && !directories[filepath.Dir(name)]) ||
			names[alias] || len(names) >= maxEntries || header.Size > maxArchive-total {
			return fmt.Errorf("unsupported or oversized archive entry %q", header.Name)
		}
		total += header.Size
		records += 512 + (header.Size+511)/512*512
		names[alias] = true
		directories[name] = dir
		if output != nil {
			if err := writeMember(output, reader, name, dir, os.FileMode(header.Mode)); err != nil {
				return err
			}
		}
	}
	padding, err := io.ReadAll(io.LimitReader(z, 10241))
	if err != nil {
		return err
	}
	if !directories[rootName] || len(names) < 2 || stream.read != records+1024 || len(padding) > 10240 ||
		slices.ContainsFunc(padding, func(b byte) bool { return b != 0 }) {
		return fmt.Errorf("invalid portable archive end or padding")
	}
	if _, err := source.ReadByte(); err != io.EOF {
		return fmt.Errorf("unexpected bytes after the portable gzip stream")
	}
	return nil
}

func writeMember(root *os.Root, reader io.Reader, name string, dir bool, mode os.FileMode) error {
	if dir {
		if err := root.Mkdir(name, mode); err != nil {
			return err
		}
		directory, err := root.Open(name)
		if err != nil {
			return err
		}
		defer directory.Close()
		return directory.Chmod(mode)
	}
	out, err := root.OpenFile(name, os.O_CREATE|os.O_EXCL|os.O_WRONLY, mode)
	if err != nil {
		return err
	}
	_, copyErr := io.Copy(out, reader)
	if copyErr == nil {
		copyErr = out.Chmod(mode)
	}
	closeErr := out.Close()
	if copyErr != nil {
		return copyErr
	}
	return closeErr
}

func readManifest(image string, pins packageIdentity) (map[string]entry, error) {
	var record struct {
		Schema    string                       `json:"schema"`
		Version   string                       `json:"version"`
		Target    string                       `json:"target"`
		JarSHA256 string                       `json:"jarSha256"`
		Entries   map[string][]json.RawMessage `json:"entries"`
	}
	data, err := readMetadata(filepath.Join(image, "manifest"), maxManifest)
	if err != nil {
		return nil, err
	}
	if fmt.Sprintf("%x", sha256.Sum256(data)) != pins.ManifestSHA256 {
		return nil, fmt.Errorf("manifest SHA-256 differs from this installer")
	}
	if err := json.Unmarshal(data, &record); err != nil {
		return nil, err
	}
	if record.Schema != packageSchema || record.Target != pins.Target || record.Version != pins.Version ||
		record.JarSHA256 != pins.JarSHA256 || len(record.Entries) >= maxEntries {
		return nil, fmt.Errorf("package manifest identifies a different release or target")
	}
	result := make(map[string]entry, len(record.Entries)+1)
	for path, values := range record.Entries {
		var kind string
		var e entry
		if len(values) < 2 || json.Unmarshal(values[0], &kind) != nil || json.Unmarshal(values[1], &e.Mode) != nil ||
			!validInventoryPath(path) {
			return nil, fmt.Errorf("invalid manifest entry %q", path)
		}
		e.Directory = kind == "d"
		if e.Directory {
			if len(values) != 2 || e.Mode != 0755 {
				return nil, fmt.Errorf("invalid manifest directory %q", path)
			}
		} else if kind != "f" || len(values) != 4 || !slices.Contains([]uint32{0444, 0644, 0755}, e.Mode) ||
			json.Unmarshal(values[2], &e.Bytes) != nil || e.Bytes < 0 || e.Bytes > maxArchive ||
			json.Unmarshal(values[3], &e.SHA256) != nil || !shaPattern.MatchString(e.SHA256) {
			return nil, fmt.Errorf("invalid manifest file %q", path)
		}
		result[path] = e
	}
	if _, exists := result["manifest"]; exists || result["lib/gridgrind.jar"].SHA256 != pins.JarSHA256 ||
		result["bin/gridgrind"].Mode != 0755 || result["runtime/bin/java"].Mode != 0755 {
		return nil, fmt.Errorf("missing required launcher, runtime or retained JAR")
	}
	result["manifest"] = entry{Mode: 0644, Bytes: int64(len(data)), SHA256: pins.ManifestSHA256}
	return result, nil
}

func validInventoryPath(path string) bool {
	return len(path) <= 512 && !slices.ContainsFunc(strings.Split(path, "/"), func(part string) bool {
		return !archivePart(part)
	})
}
