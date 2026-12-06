package main

import (
	"crypto/rand"
	"os"
	"path/filepath"
	"unsafe"

	"golang.org/x/sys/windows"
)

func newFrozenArchive() (*os.File, error) {
	local, err := windows.KnownFolderPath(windows.FOLDERID_LocalAppData, 0)
	if err != nil {
		return nil, err
	}
	// LocalAppData is ancestry for the private file we create, not an
	// installation root. Windows may assign the profile directory to Administrators.
	ancestors, err := openDirectoryAncestry(local, false, false, nil)
	defer func() {
		for i := len(ancestors) - 1; i >= 0; i-- {
			windows.CloseHandle(ancestors[i])
		}
	}()
	if err != nil {
		return nil, err
	}
	account, err := currentAccount()
	if err != nil {
		return nil, err
	}
	security, err := privateSecurity(account)
	if err != nil {
		return nil, err
	}
	name := "gridgrind-archive-" + rand.Text()
	component, err := windows.NewNTUnicodeString(name)
	if err != nil {
		return nil, err
	}
	attributes := windows.OBJECT_ATTRIBUTES{
		RootDirectory: ancestors[len(ancestors)-1], ObjectName: component, SecurityDescriptor: security,
	}
	attributes.Length = uint32(unsafe.Sizeof(attributes))
	var handle windows.Handle
	err = windows.NtCreateFile(&handle, windows.GENERIC_READ|windows.GENERIC_WRITE|windows.DELETE|windows.SYNCHRONIZE,
		&attributes, &windows.IO_STATUS_BLOCK{}, nil, windows.FILE_ATTRIBUTE_TEMPORARY, 0, windows.FILE_CREATE,
		windows.FILE_NON_DIRECTORY_FILE|windows.FILE_OPEN_REPARSE_POINT|windows.FILE_SYNCHRONOUS_IO_NONALERT|windows.FILE_DELETE_ON_CLOSE, 0, 0)
	if err != nil {
		return nil, windowsError(err)
	}
	return os.NewFile(uintptr(handle), filepath.Join(local, name)), nil
}
