// Package installlayout defines the on-disk contract shared with the Windows launcher.
package installlayout

import "regexp"

const (
	State       = ".gridgrind-install"
	Generations = "generations"
	Owner       = "owner.json"
	Active      = "active"
	Receipt     = ".gridgrind-receipt.json"
	Removal     = ".gridgrind-removal.json"
	Launcher    = "gridgrind.exe"
)

var version = regexp.MustCompile(`^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?$`)

func ValidVersion(value string) bool { return len(value) <= 64 && version.MatchString(value) }

func Generation(value string) string { return "gridgrind-" + value }
