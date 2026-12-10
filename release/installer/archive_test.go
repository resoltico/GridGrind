package main

import (
	"archive/tar"
	"bytes"
	"compress/gzip"
	"crypto/sha256"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestVerifiedArchiveCallbackUsesFrozenBytes(t *testing.T) {
	original := []byte("retained archive fixture")
	archive := filepath.Join(t.TempDir(), "archive")
	if err := os.WriteFile(archive, original, 0o600); err != nil {
		t.Fatal(err)
	}
	pins := identity{Bytes: int64(len(original)), ArchiveSHA: fmt.Sprintf("%x", sha256.Sum256(original))}
	if err := withVerifiedArchive(archive, pins, func(frozen *os.File, _ []byte) error {
		// The source can be reopened exclusively after verifying it, and
		// subsequent changes do not affect the frozen bytes.
		if err := os.WriteFile(archive, bytes.Repeat([]byte("X"), len(original)), 0o600); err != nil {
			return err
		}
		actual, err := io.ReadAll(frozen)
		if err != nil {
			return err
		}
		if !bytes.Equal(original, actual) {
			return fmt.Errorf("frozen bytes changed: %q", actual)
		}
		return nil
	}); err != nil {
		t.Fatal(err)
	}
	called := false
	err := withVerifiedArchive(archive, pins, func(_ *os.File, _ []byte) error {
		called = true
		return nil
	})
	if called || err == nil || !strings.Contains(err.Error(), "SHA-256 differs") {
		t.Fatalf("changed archive called intake=%t, error: %v", called, err)
	}
}

func createTestTar(t *testing.T, version string, jar []byte) []byte {
	t.Helper()
	var compressed bytes.Buffer
	encoder := gzip.NewWriter(&compressed)
	writer := tar.NewWriter(encoder)
	root := "gridgrind-" + version
	for _, header := range []*tar.Header{
		{Name: root + "/", Typeflag: tar.TypeDir, Mode: 0o755, Format: tar.FormatUSTAR},
		{Name: root + "/lib/", Typeflag: tar.TypeDir, Mode: 0o755, Format: tar.FormatUSTAR},
		{Name: root + "/lib/gridgrind.jar", Typeflag: tar.TypeReg, Mode: 0o644, Size: int64(len(jar)), Format: tar.FormatUSTAR},
	} {
		if err := writer.WriteHeader(header); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := writer.Write(jar); err != nil {
		t.Fatal(err)
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	if err := encoder.Close(); err != nil {
		t.Fatal(err)
	}
	return compressed.Bytes()
}

func TestTarExtractionChecksJarAndGzipTrailer(t *testing.T) {
	const version = "1.0.0"
	jar := []byte("portable extraction fixture")
	valid := createTestTar(t, version, jar)
	corruptTrailer := append([]byte(nil), valid...)
	corruptTrailer[len(corruptTrailer)-8] ^= 0x01
	jarDigest := fmt.Sprintf("%x", sha256.Sum256(jar))
	for _, example := range []struct {
		name      string
		archive   []byte
		jarDigest string
		want      string
	}{
		{name: "verified", archive: valid, jarDigest: jarDigest},
		{name: "wrong retained JAR", archive: valid, jarDigest: strings.Repeat("0", 64), want: "retained JAR SHA-256"},
		{name: "bad gzip trailer", archive: corruptTrailer, jarDigest: jarDigest, want: "invalid checksum"},
	} {
		t.Run(example.name, func(t *testing.T) {
			work := t.TempDir()
			destination := filepath.Join(work, "stage")
			if err := os.Mkdir(destination, 0o700); err != nil {
				t.Fatal(err)
			}
			source := filepath.Join(work, "archive")
			if err := os.WriteFile(source, example.archive, 0o600); err != nil {
				t.Fatal(err)
			}
			pins := identity{Target: "linux-arm64", Version: version, JarSHA: example.jarDigest,
				Bytes: int64(len(example.archive)), ArchiveSHA: fmt.Sprintf("%x", sha256.Sum256(example.archive))}
			err := withVerifiedArchive(source, pins, func(file *os.File, mark []byte) error {
				return extractArchive(file, pins, destination, mark)
			})
			if example.want != "" {
				if err == nil || !strings.Contains(err.Error(), example.want) {
					t.Fatalf("got %v, want %q", err, example.want)
				}
				return
			}
			if err != nil {
				t.Fatal(err)
			}
			if got, err := os.ReadFile(filepath.Join(destination, "lib", "gridgrind.jar")); err != nil || !bytes.Equal(got, jar) {
				t.Fatalf("retained JAR was %q, error %v", got, err)
			}
		})
	}
}

func TestExecutableMaterialKeepsProvenanceOnRunnableFiles(t *testing.T) {
	for path, want := range map[string]bool{
		"bin/gridgrind.exe":          true,
		"bin/GRIDGRIND.CMD":          true,
		"runtime/bin/server/jvm.dll": true,
		"lib/gridgrind.jar":          true,
		"legal/LICENSE":              false,
		"runtime/conf/security":      false,
		"bin/gridgrind.cmd.txt":      false,
	} {
		if got := executableMaterial(path); got != want {
			t.Errorf("executableMaterial(%q) = %v, want %v", path, got, want)
		}
	}
}
