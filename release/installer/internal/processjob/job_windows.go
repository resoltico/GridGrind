package processjob

import (
	"errors"
	"unsafe"

	"golang.org/x/sys/windows"
)

// BindCurrentProcess terminates descendants when the current process exits.
func BindCurrentProcess() error {
	job, err := windows.CreateJobObject(nil, nil)
	if err != nil {
		return err
	}
	var limits windows.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
	limits.BasicLimitInformation.LimitFlags = windows.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
	_, err = windows.SetInformationJobObject(job, windows.JobObjectExtendedLimitInformation,
		uintptr(unsafe.Pointer(&limits)), uint32(unsafe.Sizeof(limits)))
	if err == nil {
		err = windows.AssignProcessToJobObject(job, windows.CurrentProcess())
	}
	if err != nil {
		return errors.Join(err, windows.CloseHandle(job))
	}
	// This anonymous, non-inheritable handle belongs to the current process
	// until it exits. Windows closes it even on forced termination. Assigning
	// the process before spawning children puts them in the job at creation.
	return nil
}
