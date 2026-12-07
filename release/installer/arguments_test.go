package main

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"strings"
	"testing"
)

func TestInstallerConventionalArguments(t *testing.T) {
	old := packagePins
	t.Cleanup(func() { packagePins = old })
	pins, err := json.Marshal(identity{
		Target: hostTarget(), Version: "0.91.0", Bytes: 1,
		ArchiveSHA: strings.Repeat("a", 64), JarSHA: strings.Repeat("b", 64),
	})
	if err != nil {
		t.Fatal(err)
	}
	packagePins = string(pins)
	for _, test := range []struct {
		flag string
		want string
	}{
		{"--help", usage},
		{"-h", usage},
		{"--version", fmt.Sprintf("GridGrind 0.91.0 installer for %s.\n", hostTarget())},
	} {
		t.Run(test.flag, func(t *testing.T) {
			var out bytes.Buffer
			if err := run(context.Background(), []string{test.flag}, &out); err != nil || out.String() != test.want {
				t.Fatalf("output=%q, error=%v. Want %q", out.String(), err, test.want)
			}
			out.Reset()
			if err := run(context.Background(), []string{test.flag, "uninstall"}, &out); err == nil || out.Len() != 0 {
				t.Fatalf("combined flags: output=%q error=%v", out.String(), err)
			}
		})
	}
}
