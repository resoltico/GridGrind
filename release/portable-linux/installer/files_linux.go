package main

import (
	"bufio"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"

	"golang.org/x/sys/unix"
)

const casefold = 0x40000000 // EXT4_CASEFOLD_FL

func checkPhysicalPath(path string) error {
	if !filepath.IsAbs(path) || filepath.Clean(path) != path || len(path) > 1024 ||
		!utf8.ValidString(path) || strings.ContainsFunc(path, unicode.IsControl) {
		return fmt.Errorf("use a canonical absolute path: %q", path)
	}
	for part := range strings.SplitSeq(path, "/") {
		if reserved(part) {
			return fmt.Errorf("path enters a reserved GridGrind directory: %q", path)
		}
	}
	return nil
}

func reserved(name string) bool {
	name = strings.ToLower(name)
	return name == ownershipRoot || name == removalJournal || name == mutationLock ||
		strings.HasPrefix(name, stagePrefix)
}

func rejectACL(fd int, directory, tmpfs bool) error {
	names := []string{"system.posix_acl_access"}
	if directory {
		names = append(names, "system.posix_acl_default")
	}
	for _, name := range names {
		_, err := unix.Fgetxattr(fd, name, nil)
		switch {
		case errors.Is(err, unix.ENODATA):
		case tmpfs && errors.Is(err, unix.ENOTSUP):
			// Linux tmpfs can be built without POSIX ACL support.
		case err == nil:
			return fmt.Errorf("unsupported extended ACL")
		default:
			return fmt.Errorf("cannot verify extended ACL: %w", err)
		}
	}
	return nil
}

func mountID(fd int) (uint64, error) {
	var stat unix.Statx_t
	if err := unix.Statx(fd, "", unix.AT_EMPTY_PATH, unix.STATX_MNT_ID, &stat); err != nil {
		return 0, err
	}
	if stat.Mask&unix.STATX_MNT_ID == 0 {
		return 0, fmt.Errorf("mount identity is unavailable")
	}
	return stat.Mnt_id, nil
}

func requireExt4(fd int) (uint64, error) {
	id, err := mountID(fd)
	if err != nil {
		return 0, err
	}
	mounts, err := os.Open("/proc/self/mountinfo")
	if err != nil {
		return 0, err
	}
	defer mounts.Close()
	lines := bufio.NewScanner(mounts)
	maxMountRows := 16384
	for lines.Scan() {
		if maxMountRows == 0 {
			return 0, fmt.Errorf("mount table exceeds its inspection limit")
		}
		maxMountRows--
		fields := strings.Fields(lines.Text())
		if len(fields) < 10 || fields[0] != strconv.FormatUint(id, 10) {
			continue
		}
		separator := 6
		for separator < len(fields) && fields[separator] != "-" {
			separator++
		}
		if separator+3 < len(fields) && fields[separator+1] == "ext4" &&
			strings.HasPrefix(fields[separator+2], "/dev/") {
			return id, nil
		}
		break
	}
	if err := lines.Err(); err != nil {
		return 0, err
	}
	return 0, fmt.Errorf("a qualified local ext4 mount is required")
}

func checkDirectory(fd int, owned, standardTemp bool) error {
	var info unix.Stat_t
	if err := unix.Fstat(fd, &info); err != nil {
		return err
	}
	uid := uint32(os.Getuid())
	if owned {
		if info.Uid != uid || info.Mode&07022 != 0 {
			return fmt.Errorf("the installation directory must be account-owned and writable only by your account")
		}
	} else if (info.Uid != uid && info.Uid != 0) || (info.Mode&0022 != 0 && info.Mode&01000 == 0) {
		return fmt.Errorf("unsafe namespace owner or permissions")
	}
	var fs unix.Statfs_t
	if err := unix.Fstatfs(fd, &fs); err != nil {
		return err
	}
	if err := rejectACL(fd, true, standardTemp && fs.Type == unix.TMPFS_MAGIC); err != nil {
		return err
	}
	if fs.Type == unix.EXT4_SUPER_MAGIC {
		flags, err := unix.IoctlGetInt(fd, unix.FS_IOC_GETFLAGS)
		if err != nil {
			return err
		}
		if flags&casefold != 0 {
			return fmt.Errorf("case-insensitive ext4 directories are unsupported")
		}
	}
	return nil
}

const directoryFlags = unix.O_RDONLY | unix.O_DIRECTORY | unix.O_NOFOLLOW | unix.O_CLOEXEC

// openDirectory checks every namespace component through its retained parent.
// Only the two suffix components of the default bin may be created.
func openDirectory(path string, defaultHome string, create bool) (*os.File, uint64, error) {
	return walkDirectory(path, defaultHome, create, false)
}

func openIntakeDirectory(path string) (*os.File, uint64, error) {
	return walkDirectory(path, "", false, true)
}

func walkDirectory(path string, defaultHome string, create, intake bool) (*os.File, uint64, error) {
	if err := checkPhysicalPath(path); err != nil {
		return nil, 0, err
	}
	fd, err := unix.Open("/", directoryFlags, 0)
	if err != nil {
		return nil, 0, err
	}
	defer func() {
		if fd >= 0 {
			unix.Close(fd)
		}
	}()
	current := "/"
	if err := checkDirectory(fd, false, false); err != nil {
		return nil, 0, fmt.Errorf("%s: %w", current, err)
	}
	for part := range strings.SplitSeq(strings.TrimPrefix(path, "/"), "/") {
		if part == "" {
			continue
		}
		next := filepath.Join(current, part)
		child, err := unix.Openat(fd, part, directoryFlags, 0)
		missingDefault := defaultHome != "" && (current == defaultHome || current == filepath.Join(defaultHome, ".local"))
		if errors.Is(err, unix.ENOENT) && missingDefault {
			if err := checkDirectory(fd, true, false); err != nil {
				return nil, 0, fmt.Errorf("%s: %w", current, err)
			}
			if _, err := requireExt4(fd); err != nil {
				return nil, 0, fmt.Errorf("%s: %w", current, err)
			}
			if !create {
				return nil, 0, nil
			}
			if err := unix.Mkdirat(fd, part, 0700); err != nil && !errors.Is(err, unix.EEXIST) {
				return nil, 0, fmt.Errorf("%s: %w", next, err)
			}
			child, err = unix.Openat(fd, part, directoryFlags, 0)
		}
		if err != nil {
			return nil, 0, fmt.Errorf("%s: %w", next, err)
		}
		unix.Close(fd)
		fd, current = child, next
		standardTemp := intake && (current == "/tmp" || strings.HasPrefix(current, "/tmp/"))
		if err := checkDirectory(fd, current == path && defaultHome != "", standardTemp); err != nil {
			return nil, 0, fmt.Errorf("%s: %w", current, err)
		}
		if standardTemp && current == "/tmp" {
			var info unix.Stat_t
			if err := unix.Fstat(fd, &info); err != nil || info.Uid != 0 || info.Mode&07777 != 01777 {
				return nil, 0, fmt.Errorf("/tmp must be root-owned with mode 1777")
			}
		}
	}
	id, err := requireExt4(fd)
	if intake && (path == "/tmp" || strings.HasPrefix(path, "/tmp/")) {
		var fs unix.Statfs_t
		if unix.Fstatfs(fd, &fs) == nil && fs.Type == unix.TMPFS_MAGIC {
			id, err = mountID(fd)
		}
	}
	if err != nil {
		return nil, 0, fmt.Errorf("%s: %w", path, err)
	}
	result := os.NewFile(uintptr(fd), path)
	fd = -1
	return result, id, nil
}

func openOrdinary(path string) (*os.File, error) {
	return openOrdinaryAt(unix.AT_FDCWD, path)
}

func openOrdinaryAt(parent int, path string) (*os.File, error) {
	fd, err := unix.Openat(parent, path, unix.O_PATH|unix.O_NOFOLLOW|unix.O_CLOEXEC, 0)
	if err != nil {
		return nil, err
	}
	defer unix.Close(fd)
	var info unix.Stat_t
	if err := unix.Fstat(fd, &info); err != nil {
		return nil, err
	}
	if info.Mode&unix.S_IFMT != unix.S_IFREG {
		return nil, fmt.Errorf("expected an ordinary file at %q", path)
	}
	return os.Open(fmt.Sprintf("/proc/self/fd/%d", fd))
}

func renameAbsent(source, destination string) error {
	return unix.Renameat2(unix.AT_FDCWD, source, unix.AT_FDCWD, destination, unix.RENAME_NOREPLACE)
}
