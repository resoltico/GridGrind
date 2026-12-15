package main

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"time"
	"unicode/utf8"
	"unsafe"

	"golang.org/x/sys/windows"
	"gridgrind/installer/internal/launcherargs"
	"gridgrind/installer/internal/processjob"
)

const (
	noDeleteShare   = windows.FILE_SHARE_READ | windows.FILE_SHARE_WRITE
	fileDeleteChild = 0x40
	// FILE_INFORMATION_CLASS::FileRenameInformationEx.
	fileRenameInformationEx = 65
)

func defaultLocations() (data, bin string, err error) {
	local, err := windows.KnownFolderPath(windows.FOLDERID_LocalAppData, 0)
	if err != nil {
		return "", "", err
	}
	data = filepath.Join(local, "Programs", "GridGrind")
	return data, filepath.Join(data, "bin"), nil
}

func currentAccount() (*windows.SID, error) {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		return nil, err
	}
	return user.User.Sid, nil
}

func privateSecurity(account *windows.SID) (*windows.SECURITY_DESCRIPTOR, error) {
	sid := account.String()
	return windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;OICI;FA;;;" + sid + ")(A;OICI;FA;;;SY)")
}

func lockInstallLocations(l locations) (func(), error) {
	unlock, err := lockLocations(l.data, l.bin)
	if err != nil {
		return nil, err
	}
	if err := l.checkExistingState(); err != nil {
		unlock()
		return nil, err
	}
	return unlock, nil
}

// Windows locks the installing account with a named mutex.
func lockLocations(_, _ string) (func(), error) {
	account, err := currentAccount()
	if err != nil {
		return nil, err
	}
	name, err := windows.UTF16PtrFromString(`Global\GridGrind-Installer-` + account.String())
	if err != nil {
		return nil, err
	}
	sid := account.String()
	security, err := windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;;GA;;;" + sid + ")(A;;GA;;;SY)")
	if err != nil {
		return nil, err
	}
	attributes := windows.SecurityAttributes{Length: uint32(unsafe.Sizeof(windows.SecurityAttributes{})), SecurityDescriptor: security}
	// Windows mutex ownership is attached to the OS thread, even across a Go call.
	runtime.LockOSThread()
	handle, err := windows.CreateMutex(&attributes, false, name)
	if err != nil && !errors.Is(err, windows.ERROR_ALREADY_EXISTS) {
		runtime.UnlockOSThread()
		return nil, err
	}
	wait, err := windows.WaitForSingleObject(handle, 0)
	if err != nil || (wait != windows.WAIT_OBJECT_0 && wait != windows.WAIT_ABANDONED) {
		windows.CloseHandle(handle)
		runtime.UnlockOSThread()
		if wait == uint32(windows.WAIT_TIMEOUT) && err == nil {
			return nil, errInstallationBusy
		}
		if err != nil {
			return nil, fmt.Errorf("wait for the GridGrind installer mutex: %w", err)
		}
		return nil, fmt.Errorf("unexpected result waiting for the GridGrind installer mutex: %d", wait)
	}
	return func() {
		windows.ReleaseMutex(handle)
		windows.CloseHandle(handle)
		runtime.UnlockOSThread()
	}, nil
}

func prepareDirectory(name string, create bool) error {
	_, err := prepareDirectoryTracking(name, create)
	return err
}

func createInstallDirectory(name string) (bool, error) {
	return prepareDirectoryTracking(name, true)
}

func prepareDirectoryTracking(name string, create bool) (bool, error) {
	volume := filepath.VolumeName(name)
	if !utf8.ValidString(name) || strings.ContainsAny(name, "\r\n\x00") || !filepath.IsAbs(name) ||
		filepath.Clean(name) != name || len(volume) != 2 || len(name) <= 3 {
		return false, fmt.Errorf("use an absolute directory below a Windows drive root: %q", name)
	}
	disk, err := windows.UTF16PtrFromString(volume + `\`)
	if err != nil {
		return false, err
	}
	if windows.GetDriveType(disk) != windows.DRIVE_FIXED {
		return false, fmt.Errorf("the GridGrind installation requires a local fixed drive: %q", name)
	}
	var created bool
	ancestors, err := openDirectoryAncestry(name, create, true, &created)
	for i := len(ancestors) - 1; i >= 0; i-- {
		windows.CloseHandle(ancestors[i])
	}
	return created, err
}

func openDirectoryAncestry(name string, create, accountOwnedLeaf bool, created *bool) ([]windows.Handle, error) {
	account, err := currentAccount()
	if err != nil {
		return nil, err
	}
	security, err := privateSecurity(account)
	if err != nil {
		return nil, err
	}
	root, err := openWindowsObject(name[:3], windows.READ_CONTROL|windows.FILE_TRAVERSE, noDeleteShare)
	if err != nil {
		return nil, err
	}
	handles := []windows.Handle{root}
	var capabilities uint32
	if err := windows.GetVolumeInformationByHandle(root, nil, 0, nil, nil, &capabilities, nil, 0); err != nil {
		return handles, err
	}
	const required = windows.FILE_PERSISTENT_ACLS | windows.FILE_NAMED_STREAMS
	if capabilities&required != required {
		return handles, fmt.Errorf("the GridGrind installation requires filesystem access controls and named streams: %q", name)
	}
	if err := checkWindowsDirectory(root, name[:3], account, false); err != nil {
		return handles, err
	}
	parts := strings.Split(name[3:], `\`)
	current := name[:3]
	for i, part := range parts {
		if !filepath.IsLocal(part) || strings.ContainsAny(part, `/:\`) || strings.TrimRight(part, " .") != part {
			return handles, fmt.Errorf("the installation directory name is ambiguous: %q", part)
		}
		current = filepath.Join(current, part)
		parent := handles[len(handles)-1]
		child, err := openChildDirectory(parent, part, windows.FILE_OPEN, nil)
		if errors.Is(err, os.ErrNotExist) && create {
			child, err = openChildDirectory(parent, part, windows.FILE_CREATE, security)
			if created != nil && i == len(parts)-1 {
				*created = err == nil
			}
			if errors.Is(err, os.ErrExist) {
				child, err = openChildDirectory(parent, part, windows.FILE_OPEN, nil)
			}
		}
		if err != nil {
			component, encodeErr := windows.UTF16PtrFromString(extendedWindowsPath(current))
			if encodeErr == nil {
				if attributes, attrErr := windows.GetFileAttributes(component); attrErr == nil &&
					attributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
					return handles, linkedDirectoryError(current)
				}
			}
			return handles, &os.PathError{Op: "open installation directory", Path: current, Err: err}
		}
		handles = append(handles, child)
		if err := checkWindowsDirectory(child, current, account, accountOwnedLeaf && i == len(parts)-1); err != nil {
			return handles, err
		}
	}
	return handles, nil
}

func openChildDirectory(parent windows.Handle, name string, disposition uint32, security *windows.SECURITY_DESCRIPTOR) (windows.Handle, error) {
	component, err := windows.NewNTUnicodeString(name)
	if err != nil {
		return 0, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{
		RootDirectory: parent, ObjectName: component, Attributes: windows.OBJ_CASE_INSENSITIVE, SecurityDescriptor: security,
	}
	attributes.Length = uint32(unsafe.Sizeof(attributes))
	var child windows.Handle
	err = windows.NtCreateFile(&child, windows.SYNCHRONIZE|windows.READ_CONTROL|windows.FILE_TRAVERSE|windows.FILE_READ_ATTRIBUTES,
		&attributes, &windows.IO_STATUS_BLOCK{}, nil, windows.FILE_ATTRIBUTE_NORMAL, noDeleteShare,
		disposition, windows.FILE_DIRECTORY_FILE|windows.FILE_OPEN_REPARSE_POINT|windows.FILE_SYNCHRONOUS_IO_NONALERT, 0, 0)
	return child, windowsError(err)
}

func checkWindowsDirectory(handle windows.Handle, name string, account *windows.SID, leaf bool) error {
	return checkWindowsDirectoryAuthority(handle, name, account, leaf, leaf)
}

func checkWindowsDirectoryAuthority(handle windows.Handle, name string, account *windows.SID, strictWrites, accountOwner bool) error {
	info, err := windowsFileInfo(handle)
	if info.FileAttributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
		return linkedDirectoryError(name)
	}
	if err != nil {
		return err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY == 0 {
		return fmt.Errorf("expected an ordinary installation directory at %q", name)
	}

	security, err := windows.GetSecurityInfo(handle, windows.SE_FILE_OBJECT, windows.OWNER_SECURITY_INFORMATION|windows.DACL_SECURITY_INFORMATION)
	if err != nil {
		return err
	}
	owner, _, err := security.Owner()
	if err != nil {
		return err
	}
	if owner == nil {
		return fmt.Errorf("the installation path has no owner at %q", name)
	}
	if accountOwner && !owner.Equals(account) || !trustedPrincipal(owner, account) {
		class := "Windows principal"
		switch sid := owner.String(); {
		case strings.HasPrefix(sid, "S-1-5-80-"):
			class = "Windows service"
		case strings.HasPrefix(sid, "S-1-5-21-"):
			class = "Windows account"
		case strings.HasPrefix(sid, "S-1-5-32-"):
			class = "built-in Windows group"
		}
		return fmt.Errorf("the installation path has an untrusted owner %s at %q (%s); choose a directory owned by your account", principalLabel(owner), name, class)
	}

	dacl, _, err := security.DACL()
	if err != nil {
		return err
	}
	if dacl == nil {
		return fmt.Errorf("the installation path has no restrictive access control list at %q", name)
	}
	rights := windows.ACCESS_MASK(windows.DELETE | fileDeleteChild | windows.WRITE_DAC | windows.WRITE_OWNER | windows.GENERIC_ALL)
	if strictWrites {
		rights |= windows.FILE_WRITE_DATA | windows.FILE_APPEND_DATA | windows.FILE_WRITE_EA |
			windows.FILE_WRITE_ATTRIBUTES | windows.GENERIC_WRITE
	}
	for i := uint32(0); i < uint32(dacl.AceCount); i++ {
		var ace *windows.ACCESS_ALLOWED_ACE
		if err := windows.GetAce(dacl, i, &ace); err != nil {
			return err
		}
		if !strictWrites && ace.Header.AceFlags&windows.INHERIT_ONLY_ACE != 0 {
			continue
		}
		switch ace.Header.AceType {
		case windows.ACCESS_DENIED_ACE_TYPE:
			continue
		case windows.ACCESS_ALLOWED_ACE_TYPE:
			sid := (*windows.SID)(unsafe.Pointer(&ace.SidStart))
			if capabilityPrincipal(sid) {
				continue
			}
			if ace.Mask&rights == 0 || trustedPrincipal(sid, account) {
				continue
			}
			// A creator-owner placeholder in an inherited entry grants rights
			// to GridGrind's own account on the children it creates.
			if ace.Header.AceFlags&windows.INHERIT_ONLY_ACE != 0 && sid.IsWellKnown(windows.WinCreatorOwnerSid) {
				continue
			}
			return fmt.Errorf("the installation path may be modified by %s at %q; choose a directory that grants write access only to your account and Windows administrators", principalLabel(sid), name)
		}
		return fmt.Errorf("the installation path has an unsupported access entry at %q; choose a private directory", name)
	}
	return nil
}

func capabilityPrincipal(sid *windows.SID) bool {
	name := sid.String()
	return strings.HasPrefix(name, "S-1-15-2-") || strings.HasPrefix(name, "S-1-15-3-")
}

func principalLabel(sid *windows.SID) string {
	label := sid.String()
	account, domain, _, err := sid.LookupAccount("")
	if err != nil {
		return label
	}
	if domain != "" {
		account = domain + `\` + account
	}
	return label + " (" + account + ")"
}

func trustedPrincipal(sid, account *windows.SID) bool {
	// Windows Resource Protection delegates ownership to the operating
	// system's Windows Modules Installer service. Other service SIDs do
	// not inherit this authority.
	const trustedInstallerSID = "S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464"
	return sid.Equals(account) || sid.IsWellKnown(windows.WinLocalSystemSid) ||
		sid.IsWellKnown(windows.WinBuiltinAdministratorsSid) || sid.String() == trustedInstallerSID
}

func extendedWindowsPath(name string) string {
	switch {
	case strings.HasPrefix(name, `\\?\`):
		return name
	case strings.HasPrefix(name, `\\`):
		return `\\?\UNC\` + name[2:]
	default:
		return `\\?\` + name
	}
}

func openWindowsObject(name string, access, share uint32) (windows.Handle, error) {
	pointer, err := windows.UTF16PtrFromString(extendedWindowsPath(name))
	if err != nil {
		return 0, err
	}
	handle, err := windows.CreateFile(pointer, access|windows.FILE_READ_ATTRIBUTES, share, nil, windows.OPEN_EXISTING,
		windows.FILE_FLAG_BACKUP_SEMANTICS|windows.FILE_FLAG_OPEN_REPARSE_POINT, 0)
	return handle, windowsError(err)
}

func windowsError(err error) error {
	var status windows.NTStatus
	if errors.As(err, &status) {
		if errno := status.Errno(); errors.Is(errno, os.ErrNotExist) || errors.Is(errno, os.ErrExist) {
			return errors.Join(errno, err)
		}
	}
	return err
}

func finalWindowsPath(handle windows.Handle) (string, error) {
	var path [windows.MAX_LONG_PATH]uint16
	size, err := windows.GetFinalPathNameByHandle(handle, &path[0], uint32(len(path)), 0)
	if err != nil {
		return "", err
	}
	if size == 0 || size >= uint32(len(path)) {
		return "", errors.New("the held Windows file has no usable path")
	}
	return windows.UTF16ToString(path[:size]), nil
}

func windowsFileInfo(handle windows.Handle) (windows.ByHandleFileInformation, error) {
	var info windows.ByHandleFileInformation
	if err := windows.GetFileInformationByHandle(handle, &info); err != nil {
		return info, err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_REPARSE_POINT != 0 {
		return info, errors.New("the Windows installation entry is a reparse point")
	}
	return info, nil
}

func windowsIdentity(info windows.ByHandleFileInformation) string {
	return fmt.Sprintf("%08x:%08x%08x", info.VolumeSerialNumber, info.FileIndexHigh, info.FileIndexLow)
}

func fileIdentity(name string) (string, error) {
	handle, err := openWindowsObject(name, 0, noDeleteShare|windows.FILE_SHARE_DELETE)
	if err != nil {
		return "", err
	}
	defer windows.CloseHandle(handle)
	info, err := windowsFileInfo(handle)
	if err != nil {
		return "", err
	}
	if err := inspectRemovalStreams(handle, name, info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0); err != nil {
		return "", err
	}
	return windowsIdentity(info), nil
}

func removeOwned(name, recorded string) error {
	deadline := time.Now().Add(5 * time.Second)
	for pause := 50 * time.Millisecond; ; pause = min(pause*2, time.Second) {
		err := removeOwnedOnce(name, recorded)
		if !isWindowsDeleteRefusal(err) {
			return err
		}
		remaining := time.Until(deadline)
		if remaining <= 0 {
			return &installationEntryBusy{path: name, cause: err}
		}
		time.Sleep(min(pause, remaining))
	}
}

func isWindowsDeleteRefusal(err error) bool {
	return errors.Is(err, windows.ERROR_SHARING_VIOLATION) ||
		errors.Is(err, windows.ERROR_DELETE_PENDING) ||
		errors.Is(err, windows.STATUS_SHARING_VIOLATION) ||
		errors.Is(err, windows.STATUS_DELETE_PENDING) ||
		errors.Is(err, windows.STATUS_CANNOT_DELETE)
}

func removeOwnedOnce(name, recorded string) (err error) {
	handle, err := openWindowsRemovalTarget(name)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, windows.CloseHandle(handle)) }()
	info, err := windowsFileInfo(handle)
	if err != nil {
		return err
	}
	if windowsIdentity(info) != recorded {
		return fmt.Errorf("the installed object has changed at %q", name)
	}
	if err := inspectRemovalStreams(handle, name, info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY != 0); err != nil {
		return err
	}
	disposition := byte(1)
	return windowsError(windows.NtSetInformationFile(handle, &windows.IO_STATUS_BLOCK{}, &disposition, 1, windows.FileDispositionInformation))
}

func openWindowsRemovalTarget(name string) (windows.Handle, error) {
	// CreateFile reports delete-pending and access-denied opens as the same Win32 error.
	path, err := windows.NewNTUnicodeString(`\??\` + strings.TrimPrefix(extendedWindowsPath(name), `\\?\`))
	if err != nil {
		return 0, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{ObjectName: path, Attributes: windows.OBJ_CASE_INSENSITIVE}
	attributes.Length = uint32(unsafe.Sizeof(attributes))
	var handle windows.Handle
	err = windows.NtCreateFile(&handle, windows.DELETE|windows.FILE_READ_ATTRIBUTES|windows.SYNCHRONIZE,
		&attributes, &windows.IO_STATUS_BLOCK{}, nil, windows.FILE_ATTRIBUTE_NORMAL, windows.FILE_SHARE_READ,
		windows.FILE_OPEN, windows.FILE_OPEN_REPARSE_POINT|windows.FILE_OPEN_FOR_BACKUP_INTENT|windows.FILE_SYNCHRONOUS_IO_NONALERT, 0, 0)
	return handle, windowsError(err)
}

type windowsRename struct {
	flags  uint32
	parent windows.Handle
	length uint32
	name   [256]uint16
}

func bootstrapLocationUnavailable(err error) bool {
	var status windows.NTStatus
	if errors.As(err, &status) {
		err = status.Errno()
	}
	return errors.Is(err, os.ErrPermission) || errors.Is(err, windows.ERROR_WRITE_PROTECT) ||
		errors.Is(err, windows.ERROR_NOT_SAME_DEVICE)
}

func publishPath(source, target string, replace bool) error {
	stage, err := openWindowsObject(source, windows.DELETE, noDeleteShare)
	if err != nil {
		return err
	}
	defer windows.CloseHandle(stage)
	if _, err := windowsFileInfo(stage); err != nil {
		return err
	}
	parent, err := openWindowsObject(filepath.Dir(target), windows.FILE_TRAVERSE|windows.FILE_WRITE_DATA|windows.FILE_APPEND_DATA, noDeleteShare)
	if err != nil {
		return err
	}
	defer windows.CloseHandle(parent)
	info, err := windowsFileInfo(parent)
	if err != nil {
		return err
	}
	if info.FileAttributes&windows.FILE_ATTRIBUTE_DIRECTORY == 0 {
		return fmt.Errorf("expected an ordinary publication directory at %q", filepath.Dir(target))
	}
	name, err := windows.UTF16FromString(filepath.Base(target))
	if err != nil || len(name) >= len(windowsRename{}.name) {
		return fmt.Errorf("the installation entry name is invalid at %q", target)
	}
	record := windowsRename{parent: parent, length: uint32((len(name) - 1) * 2)}
	class := uint32(windows.FileRenameInformation)
	if replace {
		record.flags = windows.FILE_RENAME_REPLACE_IF_EXISTS | windows.FILE_RENAME_POSIX_SEMANTICS
		class = fileRenameInformationEx
	}
	copy(record.name[:], name)
	return windowsError(windows.NtSetInformationFile(stage, &windows.IO_STATUS_BLOCK{},
		(*byte)(unsafe.Pointer(&record)), uint32(unsafe.Offsetof(record.name))+record.length, class))
}

func isInUse(err error) bool {
	return errors.Is(err, windows.ERROR_SHARING_VIOLATION) || errors.Is(err, windows.STATUS_SHARING_VIOLATION) ||
		errors.Is(err, windows.ERROR_USER_MAPPED_FILE) || errors.Is(err, windows.STATUS_USER_MAPPED_FILE)
}

func checkHost() error {
	var process, native uint16
	if err := windows.IsWow64Process2(windows.CurrentProcess(), &process, &native); err != nil {
		return err
	}
	if process != 0 {
		return errors.New("use the GridGrind installer for your native Windows architecture")
	}
	return nil
}

func pathHint(string) string {
	return ""
}

func checkGenerationIdle(name string) error {
	handle, err := openWindowsObject(name, windows.DELETE, noDeleteShare|windows.FILE_SHARE_DELETE)
	if err != nil {
		return err
	}
	return windows.CloseHandle(handle)
}

func checkStagedJava(generation string) error {
	return launcherargs.Check(filepath.Join(generation, "lib", "gridgrind.jar"))
}

func bindInstallerLifetime() error { return processjob.BindCurrentProcess() }
