package main

import (
	"archive/zip"
	"bytes"
	"compress/flate"
	"context"
	"crypto/sha256"
	"encoding/binary"
	"fmt"
	"hash/crc32"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

const root = "gridgrind-1.0.0"

var jar = []byte("exact retained GridGrind JAR fixture")

type archiveMember struct {
	name            string
	mode            fs.FileMode
	data            []byte
	deflated        bool
	extraCompressed bool
}

func peHeader(machine uint16, library bool) []byte {
	data := make([]byte, 1024)
	copy(data, "MZ")
	binary.LittleEndian.PutUint32(data[60:], 64)
	copy(data[64:], "PE\x00\x00")
	binary.LittleEndian.PutUint16(data[68:], machine)
	binary.LittleEndian.PutUint16(data[70:], 1)
	binary.LittleEndian.PutUint16(data[84:], 112)
	characteristics := uint16(2)
	if library {
		characteristics |= 0x2000
	}
	binary.LittleEndian.PutUint16(data[86:], characteristics)
	binary.LittleEndian.PutUint16(data[88:], 0x20b)
	binary.LittleEndian.PutUint32(data[148:], 512)
	binary.LittleEndian.PutUint32(data[216:], 512)
	binary.LittleEndian.PutUint32(data[220:], 512)
	return data
}

func packageMembers(machine uint16) []archiveMember {
	return []archiveMember{
		{name: root + "/", mode: fs.ModeDir | 0o755},
		{name: root + "/bin/", mode: fs.ModeDir | 0o755},
		{name: root + "/bin/gridgrind.exe", mode: 0o755, data: peHeader(machine, false), deflated: true},
		{name: root + "/lib/", mode: fs.ModeDir | 0o755},
		{name: root + "/lib/gridgrind.jar", mode: 0o644, data: jar},
		{name: root + "/runtime/", mode: fs.ModeDir | 0o755},
		{name: root + "/runtime/bin/", mode: fs.ModeDir | 0o755},
		{name: root + "/runtime/bin/java.exe", mode: 0o755, data: peHeader(machine, false)},
		{name: root + "/runtime/bin/server/", mode: fs.ModeDir | 0o755},
		{name: root + "/runtime/bin/server/jvm.dll", mode: 0o644, data: peHeader(machine, true)},
	}
}

func zipBytes(t *testing.T, members []archiveMember) []byte {
	t.Helper()
	var archive bytes.Buffer
	writer := zip.NewWriter(&archive)
	for _, member := range members {
		data := member.data
		method := uint16(zip.Store)
		if member.deflated {
			method = zip.Deflate
			var compressed bytes.Buffer
			encoder, err := flate.NewWriter(&compressed, flate.DefaultCompression)
			if err != nil {
				t.Fatal(err)
			}
			if _, err := encoder.Write(data); err != nil {
				t.Fatal(err)
			}
			if err := encoder.Close(); err != nil {
				t.Fatal(err)
			}
			data = compressed.Bytes()
			if member.extraCompressed {
				data = append(data, 0x42)
			}
		}
		header := zip.FileHeader{Name: member.name, ReaderVersion: 20, Method: method, CRC32: crc32.ChecksumIEEE(member.data),
			CompressedSize64: uint64(len(data)), UncompressedSize64: uint64(len(member.data))}
		header.SetMode(member.mode)
		entry, err := writer.CreateRaw(&header)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := entry.Write(data); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	return archive.Bytes()
}

func TestBoundCommandAcceptsBothNativeArchitectures(t *testing.T) {
	for target, machine := range map[string]uint16{"windows-x64": 0x8664, "windows-arm64": 0xaa64} {
		t.Run(target, func(t *testing.T) {
			data := zipBytes(t, packageMembers(machine))
			name := filepath.Join(t.TempDir(), "candidate.zip")
			if err := os.WriteFile(name, data, 0o600); err != nil {
				t.Fatal(err)
			}
			args := []string{"verify", "--archive", name, "--target", target, "--version", "1.0.0", "--bytes", fmt.Sprint(len(data)),
				"--sha256", fmt.Sprintf("%x", sha256.Sum256(data)), "--jar-sha256", fmt.Sprintf("%x", sha256.Sum256(jar))}
			var output bytes.Buffer
			if err := run(context.Background(), args, &output); err != nil || !strings.Contains(output.String(), target) {
				t.Fatalf("got %q, error %v", output.String(), err)
			}
			args[10] = strings.Repeat("0", 64)
			if err := run(context.Background(), args, &output); err == nil || !strings.Contains(err.Error(), "archive length or SHA-256") {
				t.Fatalf("wrong archive digest returned %v", err)
			}
		})
	}
}

func TestWindowsNamespaceAndMetadataRefusals(t *testing.T) {
	for _, name := range []string{"../outside", "/absolute", "C:drive-relative", `parent\\real`, "folder:stream",
		"PRN.log", "com7.exe", "deploy.", "deploy ", "JAVA~1.EXE", "café", "a//b", "..", "./a"} {
		t.Run(name, func(t *testing.T) {
			if _, err := memberName(root+"/"+name, root, false); err == nil {
				t.Fatalf("accepted unsafe Windows spelling %q", name)
			}
		})
	}
	for _, example := range []struct {
		member archiveMember
		want   string
	}{
		{archiveMember{name: root + "/bin/GRIDGRIND.EXE", mode: 0o644}, "case-aliased"},
		{archiveMember{name: root + "/BIN/other.exe", mode: 0o644}, "exact preceding"},
		{archiveMember{name: root + "/bin/link", mode: fs.ModeSymlink | 0o777, data: []byte("gridgrind.exe")}, "unsupported ZIP member metadata"},
		{archiveMember{name: root + "/bin/payload", mode: 0o644, data: []byte("payload"), deflated: true, extraCompressed: true}, "trailing payload"},
	} {
		t.Run(example.want, func(t *testing.T) {
			data := zipBytes(t, append(packageMembers(0x8664), example.member))
			if err := check(data, 0x8664, jar); err == nil || !strings.Contains(err.Error(), example.want) {
				t.Fatalf("got %v, want %q", err, example.want)
			}
		})
	}
}

func check(data []byte, machine uint16, expectedJar []byte) error {
	_, err := inspectArchive(bytes.NewReader(data), int64(len(data)), root, fmt.Sprintf("%x", sha256.Sum256(expectedJar)), machine)
	return err
}

func TestStructureAndIdentityRefusals(t *testing.T) {
	// Each mutation changes one property of an otherwise valid archive.
	for _, example := range []struct {
		want   string
		mutate func([]byte) []byte
	}{
		{"local ZIP name", func(data []byte) []byte { data[localSize] = 'X'; return data }},
		{"local ZIP header", func(data []byte) []byte { data[6] = 8; return data }},
		{"invalid ZIP payload", func(data []byte) []byte { data[bytes.Index(data, jar)] = 0; return data }},
		{"central directory envelope", func(data []byte) []byte { return append(data, 0x42) }},
		{"unsupported disk number", func(data []byte) []byte {
			central := binary.LittleEndian.Uint32(data[len(data)-6:])
			data[central+34] = 1
			return data
		}},
		{"unsupported ZIP member metadata", func(data []byte) []byte {
			central := int(binary.LittleEndian.Uint32(data[len(data)-6:]))
			file := central + centralSize + len(root+"/") + centralSize + len(root+"/bin/")
			data[file+39] |= 4 // Windows reparse point attribute.
			return data
		}},
		{"unsupported ZIP member metadata", func(data []byte) []byte {
			central := int(binary.LittleEndian.Uint32(data[len(data)-6:]))
			file := central + centralSize + len(root+"/") + centralSize + len(root+"/bin/")
			data[file+6] = 10
			data[int(binary.LittleEndian.Uint32(data[file+42:]))+4] = 10
			return data
		}},
	} {
		t.Run(example.want, func(t *testing.T) {
			data := example.mutate(zipBytes(t, packageMembers(0x8664)))
			if err := check(data, 0x8664, jar); err == nil || !strings.Contains(err.Error(), example.want) {
				t.Fatalf("got %v, want %q", err, example.want)
			}
		})
	}
	data := zipBytes(t, packageMembers(0x8664))
	if err := check(data, 0xaa64, jar); err == nil || !strings.Contains(err.Error(), "PE architecture") {
		t.Fatalf("wrong PE target returned %v", err)
	}
	if err := check(data, 0x8664, []byte("different retained JAR")); err == nil || !strings.Contains(err.Error(), "retained JAR SHA-256") {
		t.Fatalf("wrong JAR digest returned %v", err)
	}
	members := packageMembers(0x8664)
	members[2].data = members[2].data[:90]
	if err := check(zipBytes(t, members), 0x8664, jar); err == nil || !strings.Contains(err.Error(), "PE32+ optional header") {
		t.Fatalf("truncated PE returned %v", err)
	}
}
