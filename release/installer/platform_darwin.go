package main

import (
	"encoding/binary"
	"fmt"
	"runtime"
	"unsafe"

	"golang.org/x/sys/unix"
)

func checkDirectoryAuthority(fd int) error {
	var volume unix.Statfs_t
	if err := unix.Fstatfs(fd, &volume); err != nil {
		return err
	}
	if volume.Flags&unix.MNT_LOCAL == 0 || volume.Flags&unix.MNT_IGNORE_OWNERSHIP != 0 {
		return fmt.Errorf("installation requires a local filesystem that enforces ownership")
	}

	// sys/attr.h describes the returned attributes and attrreference. The
	// variable-size value is a kauth_filesec from the SDK's sys/kauth.h.
	attributes := unix.Attrlist{
		Bitmapcount: unix.ATTR_BIT_MAP_COUNT,
		Commonattr:  unix.ATTR_CMN_RETURNED_ATTRS | unix.ATTR_CMN_EXTENDED_SECURITY,
	}
	var buffer [4096]byte // 128 supported ACL entries of 24 bytes each plus headers.
	//lint:ignore SA1019 x/sys exposes no fgetattrlist wrapper for this CGO-free build. Any syscall error refuses the path.
	_, _, errno := unix.Syscall6(unix.SYS_FGETATTRLIST, uintptr(fd), uintptr(unsafe.Pointer(&attributes)),
		uintptr(unsafe.Pointer(&buffer[0])), uintptr(len(buffer)), unix.FSOPT_REPORT_FULLSIZE, 0)
	if errno != 0 {
		return errno
	}
	return checkDirectoryACL(buffer[:])
}

func checkDirectoryACL(data []byte) error {
	const (
		lengthSize     = 4
		referenceStart = 24 // uint32 length and attribute_set_t with five uint32 masks
		referenceSize  = 8
		filesecSize    = 44
		aceSize        = 24
		filesecMagic   = 0x012cc16d
		noACL          = 0xffffffff
		maxEntries     = 128
		aceKind        = 0xf
		acePermit      = 1
		aceDeny        = 2
		// Read data, search, read attributes, read xattrs, read security,
		// and synchronize cannot grant write/delete authority.
		readOnly = 1<<1 | 1<<3 | 1<<7 | 1<<9 | 1<<11 | 1<<20
	)
	if len(data) < referenceStart {
		return fmt.Errorf("incomplete directory attributes")
	}
	size := int(binary.NativeEndian.Uint32(data[:lengthSize]))
	if size < referenceStart || size > len(data) {
		return fmt.Errorf("invalid directory attributes size")
	}
	if binary.NativeEndian.Uint32(data[4:8])&unix.ATTR_CMN_EXTENDED_SECURITY == 0 {
		return nil
	}
	if size < referenceStart+referenceSize {
		return fmt.Errorf("incomplete directory ACL reference")
	}
	offset := int(int32(binary.NativeEndian.Uint32(data[referenceStart:])))
	length := int(binary.NativeEndian.Uint32(data[referenceStart+4:]))
	start := referenceStart + offset
	if offset < referenceSize || length < filesecSize || start > size || length > size-start {
		return fmt.Errorf("directory ACL reference is out of bounds")
	}
	security := data[start : start+length]
	if binary.NativeEndian.Uint32(security) != filesecMagic {
		return fmt.Errorf("invalid directory ACL identity")
	}
	count := int(binary.NativeEndian.Uint32(security[36:40]))
	if count == noACL && length == filesecSize {
		return nil
	}
	if count > maxEntries || length != filesecSize+count*aceSize {
		return fmt.Errorf("invalid directory ACL entry count")
	}
	for offset := filesecSize; offset < length; offset += aceSize {
		flags := binary.NativeEndian.Uint32(security[offset+16:])
		rights := binary.NativeEndian.Uint32(security[offset+20:])
		switch flags & aceKind {
		case aceDeny:
		case acePermit:
			if rights&^uint32(readOnly) != 0 {
				return fmt.Errorf("directory ACL grants write or delete authority")
			}
		default:
			return fmt.Errorf("unrecognized directory ACL entry")
		}
	}
	return nil
}

func checkStickyChildMount(parent, child int) error {
	var ancestor, descendant unix.Statfs_t
	if err := unix.Fstatfs(parent, &ancestor); err != nil {
		return err
	}
	if err := unix.Fstatfs(child, &descendant); err != nil {
		return err
	}
	if ancestor.Fsid != descendant.Fsid {
		return fmt.Errorf("a writable ancestor does not protect a mounted child")
	}
	return nil
}

func fileIdentityAt(parent int, name string) (string, error) {
	var info unix.Stat_t
	if err := unix.Fstatat(parent, name, &info, unix.AT_SYMLINK_NOFOLLOW); err != nil {
		return "", err
	}
	return encodeFileIdentity(info.Uid, info.Mode, info.Ino, info.Btim.Sec, info.Btim.Nsec)
}

func renameAbsent(from int, source string, to int, target string) error {
	return unix.RenameatxNp(from, source, to, target, unix.RENAME_EXCL)
}

func checkHost() error {
	if err := checkCredentials(); err != nil {
		return err
	}
	if runtime.GOARCH != "arm64" {
		return fmt.Errorf("a native Apple Silicon macOS process is required")
	}
	translated, err := unix.SysctlUint32("sysctl.proc_translated")
	if err != nil {
		return err
	}
	if translated != 0 {
		return fmt.Errorf("a native Apple Silicon macOS process is required")
	}
	return nil
}
