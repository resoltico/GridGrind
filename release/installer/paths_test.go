package main

import (
	"io"
	"path/filepath"
	"strings"
	"testing"
)

func TestRelativeLocationFlagsAreRefused(t *testing.T) {
	for _, flag := range []string{"--data-dir", "--bin-dir"} {
		t.Run(flag, func(t *testing.T) {
			err := run([]string{"uninstall", flag, filepath.Join("relative", "gridgrind")}, io.Discard)
			if err == nil || !strings.Contains(err.Error(), flag) || !strings.Contains(err.Error(), "absolute") {
				t.Fatalf("expected an absolute-path usage error for %s: %v", flag, err)
			}
			if _, ok := err.(usageError); !ok {
				t.Fatalf("expected a usage error, got %T", err)
			}
		})
	}
}
