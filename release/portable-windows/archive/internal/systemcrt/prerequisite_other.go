//go:build !windows

package systemcrt

import "errors"

func checkSystem(string) error {
	return errors.New("checking the Microsoft Visual C++ runtime requires native Windows")
}
