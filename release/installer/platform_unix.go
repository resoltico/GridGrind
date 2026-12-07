//go:build darwin || linux

package main

import (
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"unicode"
	"unicode/utf8"

	"golang.org/x/sys/unix"
	"gridgrind/installer/internal/installlayout"
)

const directoryFlags = unix.O_RDONLY | unix.O_DIRECTORY | unix.O_NOFOLLOW | unix.O_CLOEXEC

func defaultLocations() (data, bin string, err error) {
	dataHome, binHome := os.Getenv("XDG_DATA_HOME"), os.Getenv("XDG_BIN_HOME")
	if !filepath.IsAbs(dataHome) || !filepath.IsAbs(binHome) {
		home, err := os.UserHomeDir()
		if err != nil || !filepath.IsAbs(home) {
			return "", "", fmt.Errorf("GridGrind requires an absolute home directory")
		}
		if !filepath.IsAbs(dataHome) {
			dataHome = filepath.Join(home, ".local", "share")
		}
		if !filepath.IsAbs(binHome) {
			binHome = filepath.Join(home, ".local", "bin")
		}
	}
	return filepath.Join(dataHome, "gridgrind"), filepath.Clean(binHome), nil
}

func inspectDirectory(fd int, name string, requireOwner bool) (unix.Stat_t, error) {
	var info unix.Stat_t
	if err := unix.Fstat(fd, &info); err != nil {
		return info, err
	}
	uid := uint32(os.Getuid())
	if info.Uid != uid && (requireOwner || info.Uid != 0) {
		return info, fmt.Errorf("unsafe owner of directory %q", name)
	}
	if info.Mode&0o022 != 0 && (requireOwner || info.Mode&unix.S_ISVTX == 0) {
		return info, fmt.Errorf("unsafe write permissions on directory %q", name)
	}
	if err := checkDirectoryAuthority(fd); err != nil {
		return info, fmt.Errorf("check authority of directory %q: %w", name, err)
	}
	return info, nil
}

// Open each component from its checked parent. A writable sticky parent
// protects an existing trusted child on that mount, including a child we
// create with mkdirat and then verify in the same way as other components.
func openProtectedDirectory(path string, create, requireOwner bool) (int, error) {
	return openProtectedDirectoryTracking(path, create, requireOwner, nil)
}

func openProtectedDirectoryTracking(path string, create, requireOwner bool, created *bool) (int, error) {
	if !filepath.IsAbs(path) || filepath.Clean(path) != path || !utf8.ValidString(path) ||
		strings.ContainsFunc(path, unicode.IsControl) {
		return -1, fmt.Errorf("choose an absolute, clean directory path: %q", path)
	}
	current := "/"
	fd, err := unix.Open(current, directoryFlags, 0)
	if err != nil {
		return -1, err
	}
	defer func() {
		if fd >= 0 {
			_ = unix.Close(fd)
		}
	}()
	info, err := inspectDirectory(fd, current, requireOwner && path == current)
	if err != nil {
		return -1, err
	}
	for component := range strings.SplitSeq(strings.TrimPrefix(path, "/"), "/") {
		if component == "" {
			continue
		}
		next := filepath.Join(current, component)
		child, err := unix.Openat(fd, component, directoryFlags, 0)
		if create && errors.Is(err, unix.ENOENT) {
			mkdirErr := unix.Mkdirat(fd, component, 0o700)
			if mkdirErr != nil && !errors.Is(mkdirErr, unix.EEXIST) {
				return -1, fmt.Errorf("create directory %q: %w", next, mkdirErr)
			}
			if created != nil && next == path {
				*created = mkdirErr == nil
			}
			child, err = unix.Openat(fd, component, directoryFlags, 0)
		}
		if err != nil {
			var entry unix.Stat_t
			if unix.Fstatat(fd, component, &entry, unix.AT_SYMLINK_NOFOLLOW) == nil && entry.Mode&unix.S_IFMT == unix.S_IFLNK {
				return -1, linkedDirectoryError(next)
			}
			return -1, fmt.Errorf("open directory %q: %w", next, err)
		}
		if info.Mode&0o022 != 0 {
			if err := checkSameMount(fd, child); err != nil {
				_ = unix.Close(child)
				return -1, fmt.Errorf("check mount of directory %q: %w", next, err)
			}
		}
		_ = unix.Close(fd)
		fd, current = child, next
		info, err = inspectDirectory(fd, current, requireOwner && current == path)
		if err != nil {
			return -1, err
		}
	}
	result := fd
	fd = -1
	return result, nil
}

func prepareDirectory(path string, create bool) error {
	fd, err := openProtectedDirectory(path, create, true)
	if err != nil {
		return err
	}
	return unix.Close(fd)
}

func createInstallDirectory(path string) (bool, error) {
	var created bool
	fd, err := openProtectedDirectoryTracking(path, true, true, &created)
	if err != nil {
		return created, err
	}
	return created, unix.Close(fd)
}

func prepareInstallLockPaths(data, bin string) error {
	if err := prepareDirectory(data, false); err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	parent, err := openProtectedDirectory(filepath.Dir(data), true, false)
	if err != nil {
		return err
	}
	if err := unix.Close(parent); err != nil {
		return err
	}
	return prepareDirectory(bin, true)
}

func lockLocations(data, bin string) (func(), error) {
	// Lock the data parent, which survives removal of the install root. The
	// bin lock also serializes distinct data roots with the same command path.
	dataParent := filepath.Dir(data)
	dataFD, err := openProtectedDirectory(dataParent, false, false)
	if err != nil {
		return nil, err
	}
	binFD := -1
	unlock := func() {
		if binFD >= 0 {
			_ = unix.Close(binFD)
		}
		_ = unix.Close(dataFD)
	}
	if bin != "" {
		binFD, err = openProtectedDirectory(bin, false, true)
		if err != nil {
			unlock()
			return nil, err
		}
		var left, right unix.Stat_t
		if err := errors.Join(unix.Fstat(dataFD, &left), unix.Fstat(binFD, &right)); err != nil {
			unlock()
			return nil, err
		}
		if left.Dev == right.Dev && left.Ino == right.Ino {
			_ = unix.Close(binFD)
			binFD = -1
		}
	}

	if err := unix.Flock(dataFD, unix.LOCK_EX|unix.LOCK_NB); err != nil {
		unlock()
		if errors.Is(err, unix.EAGAIN) || errors.Is(err, unix.EWOULDBLOCK) {
			return nil, errInstallationBusy
		}
		return nil, fmt.Errorf("lock installation parent %q: %w", dataParent, err)
	}
	if binFD >= 0 {
		if err := unix.Flock(binFD, unix.LOCK_EX|unix.LOCK_NB); err != nil {
			unlock()
			if errors.Is(err, unix.EAGAIN) || errors.Is(err, unix.EWOULDBLOCK) {
				return nil, errInstallationBusy
			}
			return nil, fmt.Errorf("lock command directory %q: %w", bin, err)
		}
	}
	return unlock, nil
}

func fileIdentity(path string) (string, error) {
	parent, err := openProtectedDirectory(filepath.Dir(path), false, false)
	if err != nil {
		return "", err
	}
	defer unix.Close(parent)
	return fileIdentityAt(parent, filepath.Base(path))
}

func encodeFileIdentity(uid uint32, mode uint16, ino uint64, birthSeconds, birthNanoseconds int64) (string, error) {
	if uid != uint32(os.Getuid()) {
		return "", fmt.Errorf("installation entry is owned by a different account")
	}
	switch mode & unix.S_IFMT {
	case unix.S_IFREG, unix.S_IFDIR, unix.S_IFLNK:
		return fmt.Sprintf("%d:%d:%d:%d", ino, birthSeconds, birthNanoseconds, mode&unix.S_IFMT), nil
	default:
		return "", fmt.Errorf("unsupported installation entry type")
	}
}

func removeOwned(path, identity string) error {
	parent, err := openProtectedDirectory(filepath.Dir(path), false, false)
	if err != nil {
		return err
	}
	defer unix.Close(parent)
	name := filepath.Base(path)
	actual, err := fileIdentityAt(parent, name)
	if err != nil {
		return err
	}
	if actual != identity {
		return fmt.Errorf("ownership record differs for %q", path)
	}
	err = unix.Unlinkat(parent, name, 0)
	if errors.Is(err, unix.EISDIR) || errors.Is(err, unix.EPERM) {
		err = unix.Unlinkat(parent, name, unix.AT_REMOVEDIR)
	}
	return err
}

func bootstrapLocationUnavailable(err error) bool {
	return errors.Is(err, os.ErrPermission) || errors.Is(err, unix.EROFS) || errors.Is(err, unix.EXDEV)
}

func publishPath(source, target string, replace bool) error {
	from, err := openProtectedDirectory(filepath.Dir(source), false, false)
	if err != nil {
		return err
	}
	defer unix.Close(from)
	to, err := openProtectedDirectory(filepath.Dir(target), false, false)
	if err != nil {
		return err
	}
	defer unix.Close(to)
	if replace {
		return unix.Renameat(from, filepath.Base(source), to, filepath.Base(target))
	}
	return renameAbsent(from, filepath.Base(source), to, filepath.Base(target))
}

func checkCredentials() error {
	if os.Geteuid() != os.Getuid() || os.Getegid() != os.Getgid() {
		return fmt.Errorf("GridGrind requires a process without elevated effective credentials")
	}
	return nil
}

func shellQuote(value string) string {
	return "'" + strings.ReplaceAll(value, "'", "'\\''") + "'"
}

func fishQuote(value string) string {
	return "'" + strings.NewReplacer("\\", "\\\\", "'", "\\'").Replace(value) + "'"
}

func pathHint(bin string) string {
	shell := filepath.Base(os.Getenv("SHELL"))
	// A matching directory later in PATH does not make its command reachable by name.
	if launcher, err := exec.LookPath(installlayout.POSIXLauncher); err == nil && filepath.IsAbs(launcher) {
		selected, selectedErr := os.Stat(filepath.Dir(launcher))
		installed, installedErr := os.Stat(bin)
		if selectedErr == nil && installedErr == nil && os.SameFile(selected, installed) {
			return ""
		}
	}
	if strings.ContainsRune(bin, os.PathListSeparator) {
		command := filepath.Join(bin, installlayout.POSIXLauncher)
		if shell == "fish" {
			return fmt.Sprintf("Run GridGrind by its absolute path.\n%s", fishQuote(command))
		}
		return fmt.Sprintf("Run GridGrind by its absolute path.\n%s", shellQuote(command))
	}
	instructions := "Add this line to ~/.profile and start a new login shell."
	switch shell {
	case "zsh":
		instructions = "For interactive zsh, add this line to ~/.zshrc. For non-interactive login zsh, use ~/.zprofile. If ZDOTDIR is set, use the corresponding file there."
	case "bash":
		profile := "~/.profile"
		if home, err := os.UserHomeDir(); err == nil {
			for _, name := range []string{".bash_profile", ".bash_login"} {
				filename := filepath.Join(home, name)
				if info, err := os.Stat(filename); err == nil && info.Mode().IsRegular() && unix.Access(filename, unix.R_OK) == nil {
					profile = "~/" + name
					break
				}
			}
		}
		instructions = fmt.Sprintf("For interactive non-login Bash, add this line to ~/.bashrc. For login Bash, use %s if it does not already load the line.", profile)
	case "fish":
		profile := "~/.config/fish/config.fish"
		if config := os.Getenv("XDG_CONFIG_HOME"); filepath.IsAbs(config) {
			profile = filepath.Join(config, "fish", "config.fish")
		}
		return fmt.Sprintf("Add this line to %s and open a new terminal.\nfish_add_path --path --prepend --move %s", profile, fishQuote(bin))
	}
	return fmt.Sprintf("%s\nexport PATH=%s:\"$PATH\"", instructions, shellQuote(bin))
}

func openArchiveSource(path string) (*os.File, error) {
	fd, err := unix.Open(path, unix.O_RDONLY|unix.O_NONBLOCK|unix.O_NOFOLLOW|unix.O_CLOEXEC, 0)
	if err != nil {
		return nil, err
	}
	var info unix.Stat_t
	if err := unix.Fstat(fd, &info); err != nil {
		_ = unix.Close(fd)
		return nil, err
	}
	if info.Mode&unix.S_IFMT != unix.S_IFREG {
		_ = unix.Close(fd)
		return nil, fmt.Errorf("expected a regular archive file at %q", path)
	}
	return os.NewFile(uintptr(fd), path), nil
}

func readArchiveMark(*os.File) ([]byte, error) { return nil, nil }
func applyArchiveMark(string, []byte) error    { return nil }
func isInUse(error) bool                       { return false }
func checkGenerationIdle(string) error         { return nil }

func checkStagedJava(string) error { return nil }

func bindInstallerLifetime() error { return nil }
