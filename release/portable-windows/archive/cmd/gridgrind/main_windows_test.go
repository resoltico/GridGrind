package main

import (
	"bytes"
	"encoding/json"
	"errors"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
)

func TestMain(m *testing.M) {
	if os.Getenv("GRIDGRIND_TEST_JAVA") != "1" {
		os.Exit(m.Run())
	}
	input, err := io.ReadAll(os.Stdin)
	if err != nil || string(input) != "payload" {
		os.Exit(2)
	}
	if err := json.NewEncoder(os.Stdout).Encode(os.Args[1:]); err != nil {
		os.Exit(3)
	}
	if _, err := io.WriteString(os.Stderr, "diagnostic"); err != nil {
		os.Exit(4)
	}
	os.Exit(7)
}

func TestPrivateJavaPreservesArgumentsStreamsAndExit(t *testing.T) {
	home := t.TempDir()
	java := filepath.Join(home, "runtime", "bin", "java.exe")
	if err := os.MkdirAll(filepath.Dir(java), 0o700); err != nil {
		t.Fatal(err)
	}
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(self)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(java, data, 0o700); err != nil {
		t.Fatal(err)
	}
	t.Setenv("GRIDGRIND_TEST_JAVA", "1")
	args := []string{"", "from spaces", "日本語", `one"two`, `%TEMP%!^&|<>`, `C:\a b\`}
	var output, diagnostics bytes.Buffer
	err = launch(home, args, strings.NewReader("payload"), &output, &diagnostics)
	var failed *exec.ExitError
	if !errors.As(err, &failed) || failed.ExitCode() != 7 || diagnostics.String() != "diagnostic" {
		t.Fatalf("exit %v, stderr %q", err, diagnostics.String())
	}
	var arguments []string
	if err := json.Unmarshal(output.Bytes(), &arguments); err != nil {
		t.Fatal(err)
	}
	want := append([]string{"-jar", filepath.Join(home, "lib", "gridgrind.jar")}, args...)
	if !reflect.DeepEqual(arguments, want) {
		t.Fatalf("got %q, want %q", arguments, want)
	}
}
