// Package installlayout defines the installation layout shared with the Windows launcher.
package installlayout

import (
	"regexp"
	"strings"
)

const (
	Active        = "active"
	Generations   = "generations"
	Binding       = "gridgrind.installation"
	Launcher      = "gridgrind.exe"
	POSIXLauncher = "gridgrind"
)

var (
	versionPattern = regexp.MustCompile(`^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?$`)
	digestPattern  = regexp.MustCompile(`^[a-f0-9]{64}$`)
)

func ValidVersion(value string) bool {
	return len(value) <= 64 && versionPattern.MatchString(value)
}

func Generation(version, digest string) string {
	return version + "-" + digest
}

func ValidGeneration(name string) bool {
	separator := strings.LastIndexByte(name, '-')
	return separator >= 0 && ValidVersion(name[:separator]) && digestPattern.MatchString(name[separator+1:])
}
