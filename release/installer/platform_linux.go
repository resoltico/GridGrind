package main

import (
	"bytes"
	"fmt"
	"io"
	"os"
	"runtime"

	"golang.org/x/sys/unix"
)

func checkDirectoryAuthority(fd int) error {
	var volume unix.Statfs_t
	if err := unix.Fstatfs(fd, &volume); err != nil {
		return err
	}
	// The supported local filesystems enforce Unix ownership and report
	// effective POSIX ACL write permissions in the group mode bits.
	switch volume.Type {
	case unix.EXT4_SUPER_MAGIC, unix.XFS_SUPER_MAGIC, unix.BTRFS_SUPER_MAGIC,
		unix.OVERLAYFS_SUPER_MAGIC, unix.TMPFS_MAGIC:
		return nil
	default:
		return fmt.Errorf("unsupported installation filesystem %#x", volume.Type)
	}
}

func checkStickyChildMount(parent, child int) error {
	var ancestor, descendant unix.Statx_t
	if err := unix.Statx(parent, "", unix.AT_EMPTY_PATH, unix.STATX_MNT_ID, &ancestor); err != nil {
		return err
	}
	if err := unix.Statx(child, "", unix.AT_EMPTY_PATH, unix.STATX_MNT_ID, &descendant); err != nil {
		return err
	}
	if ancestor.Mask&unix.STATX_MNT_ID == 0 || descendant.Mask&unix.STATX_MNT_ID == 0 ||
		ancestor.Mnt_id != descendant.Mnt_id {
		return fmt.Errorf("a writable ancestor does not protect a mounted child")
	}
	return nil
}

func fileIdentityAt(parent int, name string) (string, error) {
	const identityFields = unix.STATX_INO | unix.STATX_BTIME | unix.STATX_UID | unix.STATX_TYPE
	var info unix.Statx_t
	if err := unix.Statx(parent, name, unix.AT_SYMLINK_NOFOLLOW, identityFields, &info); err != nil {
		return "", err
	}
	if info.Mask&identityFields != identityFields {
		return "", fmt.Errorf("filesystem cannot establish installation entry identity for %q", name)
	}
	return encodeFileIdentity(info.Uid, info.Mode, info.Ino, info.Btime.Sec, int64(info.Btime.Nsec))
}

func renameAbsent(from int, source string, to int, target string) error {
	return unix.Renameat2(from, source, to, target, unix.RENAME_NOREPLACE)
}

func checkHost() error {
	if err := checkCredentials(); err != nil {
		return err
	}
	var host unix.Utsname
	if err := unix.Uname(&host); err != nil {
		return err
	}
	expected := map[string]string{"amd64": "x86_64", "arm64": "aarch64"}[runtime.GOARCH]
	if expected == "" || unix.ByteSliceToString(host.Machine[:]) != expected ||
		unix.ByteSliceToString(host.Sysname[:]) != "Linux" {
		return fmt.Errorf("a matching Linux x64 or ARM64 host is required")
	}

	// User-mode emulators can translate uname. Use the kernel's CPU record
	// as an independent check before installing native package bytes.
	cpu, err := os.Open("/proc/cpuinfo")
	if err != nil {
		return err
	}
	defer cpu.Close()
	var volume unix.Statfs_t
	if err := unix.Fstatfs(int(cpu.Fd()), &volume); err != nil {
		return err
	}
	if volume.Type != unix.PROC_SUPER_MAGIC {
		return fmt.Errorf("kernel CPU identification is unavailable")
	}
	data, err := io.ReadAll(io.LimitReader(cpu, 65536))
	if err != nil {
		return err
	}
	x64 := bytes.Contains(data, []byte("\nvendor_id\t:"))
	arm64 := bytes.Contains(data, []byte("\nCPU architecture:"))
	if bytes.Contains(data, []byte("VirtualApple")) ||
		(expected == "x86_64" && (!x64 || arm64)) || (expected == "aarch64" && (!arm64 || x64)) {
		return fmt.Errorf("kernel CPU architecture differs from the installer architecture")
	}
	return nil
}
