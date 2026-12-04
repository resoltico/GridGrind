package main

import (
	"archive/zip"
	"bufio"
	"bytes"
	"compress/flate"
	"crypto/sha256"
	"encoding/binary"
	"encoding/hex"
	"fmt"
	"hash/crc32"
	"io"
	"io/fs"
	"path"
	"regexp"
	"strings"
)

const (
	maxArchive  = 1 << 30
	maxMembers  = 4096
	maxName     = 240
	endSize     = 22
	localSize   = 30
	centralSize = 46
)

var component = regexp.MustCompile(`^[A-Za-z0-9._+-]+$`)

// memberName accepts one spelling per Windows entry. The package uses ASCII
// names, so ordinal case aliases can be recognized without filesystem lookup.
func memberName(name, root string, directory bool) (string, error) {
	clean := strings.TrimSuffix(name, "/")
	parts := strings.Split(clean, "/")
	if len(name) > maxName || len(parts) > 32 || parts[0] != root || directory != strings.HasSuffix(name, "/") {
		return "", fmt.Errorf("invalid archive member %q", name)
	}
	for _, part := range parts {
		stem, _, _ := strings.Cut(strings.ToUpper(part), ".")
		reserved := stem == "CON" || stem == "PRN" || stem == "AUX" || stem == "NUL" ||
			(len(stem) == 4 && (strings.HasPrefix(stem, "COM") || strings.HasPrefix(stem, "LPT")) && stem[3] >= '1' && stem[3] <= '9')
		if !component.MatchString(part) || strings.HasSuffix(part, ".") || reserved {
			return "", fmt.Errorf("unsafe Windows archive member %q", name)
		}
	}
	return clean, nil
}

// directoryEnvelope rejects extra records, archive comments, ZIP64 and split disks.
func directoryEnvelope(source io.ReaderAt, size int64) (int64, int64, int, error) {
	var end [endSize]byte
	if size < endSize || size > maxArchive {
		return 0, 0, 0, fmt.Errorf("unsupported archive size")
	}
	if _, err := source.ReadAt(end[:], size-endSize); err != nil {
		return 0, 0, 0, err
	}
	count := int(binary.LittleEndian.Uint16(end[10:]))
	length := int64(binary.LittleEndian.Uint32(end[12:]))
	start := int64(binary.LittleEndian.Uint32(end[16:]))
	if binary.LittleEndian.Uint32(end[:]) != 0x06054b50 || binary.LittleEndian.Uint32(end[4:]) != 0 ||
		int(binary.LittleEndian.Uint16(end[8:])) != count || binary.LittleEndian.Uint16(end[20:]) != 0 ||
		count < 2 || count > maxMembers || length < int64(count*centralSize) ||
		length > int64(count*(centralSize+maxName)) || start+length != size-endSize {
		return 0, 0, 0, fmt.Errorf("unsupported ZIP central directory envelope")
	}
	return start, length, count, nil
}

func memberOffset(source io.ReaderAt, item *zip.File, start, end, centralRecord int64) (int64, error) {
	var disk [2]byte
	if _, err := source.ReadAt(disk[:], centralRecord+34); err != nil || disk != [2]byte{} {
		return 0, fmt.Errorf("unsupported disk number for %q", item.Name)
	}
	var header [localSize]byte
	if _, err := source.ReadAt(header[:], start); err != nil {
		return 0, err
	}
	data := start + localSize + int64(len(item.Name))
	if binary.LittleEndian.Uint32(header[:]) != 0x04034b50 ||
		binary.LittleEndian.Uint16(header[4:]) != item.ReaderVersion ||
		binary.LittleEndian.Uint16(header[6:]) != item.Flags ||
		binary.LittleEndian.Uint16(header[8:]) != item.Method ||
		binary.LittleEndian.Uint16(header[10:]) != item.ModifiedTime ||
		binary.LittleEndian.Uint16(header[12:]) != item.ModifiedDate ||
		binary.LittleEndian.Uint32(header[14:]) != item.CRC32 ||
		uint64(binary.LittleEndian.Uint32(header[18:])) != item.CompressedSize64 ||
		uint64(binary.LittleEndian.Uint32(header[22:])) != item.UncompressedSize64 ||
		int(binary.LittleEndian.Uint16(header[26:])) != len(item.Name) ||
		binary.LittleEndian.Uint16(header[28:]) != 0 || data+int64(item.CompressedSize64) > end {
		return 0, fmt.Errorf("local ZIP header differs for %q", item.Name)
	}
	name := make([]byte, len(item.Name))
	if _, err := source.ReadAt(name, start+localSize); err != nil || !bytes.Equal(name, []byte(item.Name)) {
		return 0, fmt.Errorf("local ZIP name differs for %q", item.Name)
	}
	offset, err := item.DataOffset()
	if err != nil || offset != data {
		return 0, fmt.Errorf("noncontiguous ZIP data for %q", item.Name)
	}
	return data, nil
}

func verifyPayload(source io.ReaderAt, item *zip.File, offset int64, jarSHA string) error {
	section := io.NewSectionReader(source, offset, int64(item.CompressedSize64))
	var input io.Reader = section
	var buffered *bufio.Reader
	if item.Method == zip.Deflate {
		buffered = bufio.NewReader(section)
		decoder := flate.NewReader(buffered)
		defer decoder.Close()
		input = decoder
	}
	crc := crc32.NewIEEE()
	var output io.Writer = crc
	sha := sha256.New()
	if jarSHA != "" {
		output = io.MultiWriter(crc, sha)
	}
	count, err := io.Copy(output, io.LimitReader(input, int64(item.UncompressedSize64)+1))
	if err != nil || count != int64(item.UncompressedSize64) || crc.Sum32() != item.CRC32 {
		return fmt.Errorf("invalid ZIP payload for %q", item.Name)
	}
	consumed, err := section.Seek(0, io.SeekCurrent)
	if err != nil {
		return err
	}
	if buffered != nil {
		consumed -= int64(buffered.Buffered())
	}
	if consumed != int64(item.CompressedSize64) {
		return fmt.Errorf("unexpected trailing payload bytes in %q", item.Name)
	}
	if jarSHA != "" && hex.EncodeToString(sha.Sum(nil)) != jarSHA {
		return fmt.Errorf("retained JAR SHA-256 differs")
	}
	return nil
}

func verifyPE(file *zip.File, machine uint16, library bool) error {
	input, err := file.Open()
	if err != nil {
		return err
	}
	defer input.Close()
	var dos [64]byte
	if _, err := io.ReadFull(input, dos[:]); err != nil || string(dos[:2]) != "MZ" {
		return fmt.Errorf("missing DOS header in %q", file.Name)
	}
	offset := binary.LittleEndian.Uint32(dos[60:])
	if offset < 64 || offset > 1<<20 {
		return fmt.Errorf("invalid PE header offset in %q", file.Name)
	}
	if _, err := io.CopyN(io.Discard, input, int64(offset)-64); err != nil {
		return err
	}
	var header [24]byte
	if _, err := io.ReadFull(input, header[:]); err != nil || string(header[:4]) != "PE\x00\x00" ||
		binary.LittleEndian.Uint16(header[4:]) != machine {
		return fmt.Errorf("unexpected PE architecture or format in %q", file.Name)
	}
	attributes := binary.LittleEndian.Uint16(header[22:])
	if attributes&2 == 0 || (attributes&0x2000 != 0) != library {
		return fmt.Errorf("unexpected PE executable type in %q", file.Name)
	}
	sections := int(binary.LittleEndian.Uint16(header[6:]))
	optionalSize := int(binary.LittleEndian.Uint16(header[20:]))
	if sections < 1 || sections > 96 || optionalSize < 112 || optionalSize > 4096 {
		return fmt.Errorf("invalid PE optional header or section count in %q", file.Name)
	}
	optional := make([]byte, optionalSize)
	if _, err := io.ReadFull(input, optional); err != nil || binary.LittleEndian.Uint16(optional) != 0x20b ||
		binary.LittleEndian.Uint32(optional[108:]) > uint32((optionalSize-112)/8) {
		return fmt.Errorf("invalid PE32+ optional header in %q", file.Name)
	}
	imageHeaders := uint64(binary.LittleEndian.Uint32(optional[60:]))
	if imageHeaders < uint64(int(offset)+len(header)+optionalSize+40*sections) || imageHeaders > file.UncompressedSize64 {
		return fmt.Errorf("invalid PE header length in %q", file.Name)
	}
	var section [40]byte
	var hasData bool
	for index := 0; index < sections; index++ {
		if _, err := io.ReadFull(input, section[:]); err != nil {
			return err
		}
		size := uint64(binary.LittleEndian.Uint32(section[16:]))
		start := uint64(binary.LittleEndian.Uint32(section[20:]))
		if size != 0 {
			if start < imageHeaders || start+size > file.UncompressedSize64 {
				return fmt.Errorf("invalid PE section extent in %q", file.Name)
			}
			hasData = true
		}
	}
	if !hasData {
		return fmt.Errorf("missing PE section data in %q", file.Name)
	}
	return nil
}

func inspectArchive(source io.ReaderAt, size int64, root, jarSHA string, machine uint16) (*zip.Reader, error) {
	central, length, count, err := directoryEnvelope(source, size)
	if err != nil {
		return nil, err
	}
	reader, err := zip.NewReader(source, size)
	if err != nil {
		return nil, err
	}
	if len(reader.File) != count {
		return nil, fmt.Errorf("ZIP directory entry count differs")
	}
	entries := make(map[string]*zip.File)
	names := make(map[string]struct{})
	var cursor, directoryBytes int64
	var total uint64
	for _, item := range reader.File {
		directory := strings.HasSuffix(item.Name, "/")
		name, err := memberName(item.Name, root, directory)
		if err != nil {
			return nil, err
		}
		folded := strings.ToUpper(name)
		if _, present := names[folded]; present {
			return nil, fmt.Errorf("duplicate or case-aliased ZIP member %q", name)
		}
		if (name == root && !directory) || (name != root &&
			(entries[path.Dir(name)] == nil || !entries[path.Dir(name)].Mode().IsDir())) {
			return nil, fmt.Errorf("missing exact preceding ZIP directory parent for %q", name)
		}
		mode := item.Mode() & fs.ModeType
		unixKind := (item.ExternalAttrs >> 16) & 0o170000
		dosAttributes := uint16(item.ExternalAttrs)
		if item.Flags != 0 || item.ReaderVersion < 10 || item.ReaderVersion > 20 ||
			(item.Method == zip.Deflate && item.ReaderVersion != 20) || len(item.Extra) != 0 || item.Comment != "" ||
			item.CreatorVersion>>8 != 3 || dosAttributes&^0x10 != 0 || (dosAttributes == 0x10) != directory ||
			(directory && (mode != fs.ModeDir || unixKind != 0o040000 || item.Method != zip.Store || item.CRC32 != 0 ||
				item.UncompressedSize64 != 0 || item.CompressedSize64 != 0)) ||
			(!directory && (mode != 0 || unixKind != 0o100000 || (item.Method != zip.Store && item.Method != zip.Deflate))) ||
			item.CompressedSize64 > maxArchive || item.UncompressedSize64 > maxArchive-total {
			return nil, fmt.Errorf("unsupported ZIP member metadata for %q", name)
		}
		data, err := memberOffset(source, item, cursor, central, central+directoryBytes)
		if err != nil {
			return nil, err
		}
		cursor = data + int64(item.CompressedSize64)
		directoryBytes += centralSize + int64(len(item.Name))
		total += item.UncompressedSize64
		entries[name] = item
		names[folded] = struct{}{}
	}
	if cursor != central || directoryBytes != length {
		return nil, fmt.Errorf("unexpected records outside ZIP members")
	}
	jarName := root + "/lib/gridgrind.jar"
	if entries[jarName] == nil || !entries[jarName].Mode().IsRegular() {
		return nil, fmt.Errorf("missing retained JAR")
	}
	for _, item := range reader.File {
		offset, err := item.DataOffset()
		if err != nil {
			return nil, err
		}
		expected := ""
		if item.Name == jarName {
			expected = jarSHA
		}
		if err := verifyPayload(source, item, offset, expected); err != nil {
			return nil, err
		}
	}
	for _, role := range []struct {
		name    string
		library bool
	}{{"bin/gridgrind.exe", false}, {"runtime/bin/java.exe", false}, {"runtime/bin/server/jvm.dll", true}} {
		file := entries[root+"/"+role.name]
		if file == nil || !file.Mode().IsRegular() {
			return nil, fmt.Errorf("missing Windows binary %q", role.name)
		}
		if err := verifyPE(file, machine, role.library); err != nil {
			return nil, err
		}
	}
	return reader, nil
}
