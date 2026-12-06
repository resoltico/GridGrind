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

	"gridgrind/installer/internal/installlayout"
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

func TestPrivateLaunchersPreserveArgumentsStreamsAndExit(t *testing.T) {
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(self)
	if err != nil {
		t.Fatal(err)
	}
	t.Setenv("GRIDGRIND_TEST_JAVA", "1")
	args := []string{"", "from spaces", "日本語", `one"two`, `%TEMP%!^&|<>`, `C:\a b\`}
	home := t.TempDir()
	for _, test := range []struct {
		name       string
		executable string
		run        func(string, []string, io.Reader, io.Writer, io.Writer) error
		want       []string
	}{
		{
			name: "Java process argument transport", executable: filepath.Join(home, "runtime", "bin", "java.exe"),
			run: func(home string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
				java := filepath.Join(home, "runtime", "bin", "java.exe")
				jar := filepath.Join(home, "lib", "gridgrind.jar")
				return runChild(java, append([]string{"-jar", jar}, arguments...), input, output, diagnostics)
			},
			want: append([]string{"-jar", filepath.Join(home, "lib", "gridgrind.jar")}, args...),
		},
		{
			name: "active launcher", executable: filepath.Join(home, "bin", installlayout.Launcher), run: dispatch,
			want: args,
		},
	} {
		t.Run(test.name, func(t *testing.T) {
			if err := os.MkdirAll(filepath.Dir(test.executable), 0o700); err != nil {
				t.Fatal(err)
			}
			if err := os.WriteFile(test.executable, data, 0o700); err != nil {
				t.Fatal(err)
			}
			var output, diagnostics bytes.Buffer
			err := test.run(home, args, strings.NewReader("payload"), &output, &diagnostics)
			var failed *exec.ExitError
			if !errors.As(err, &failed) || failed.ExitCode() != 7 || diagnostics.String() != "diagnostic" {
				t.Fatalf("exit %v, stderr %q", err, diagnostics.String())
			}
			var arguments []string
			if err := json.Unmarshal(output.Bytes(), &arguments); err != nil {
				t.Fatal(err)
			}
			if !reflect.DeepEqual(arguments, test.want) {
				t.Fatalf("got %q, want %q", arguments, test.want)
			}
		})
	}
}

func TestInstalledLauncherResolvesSeparateDataAndBinDirectories(t *testing.T) {
	data := t.TempDir()
	bin := t.TempDir()
	generation := installlayout.Generation("1.2.3-rc.2", strings.Repeat("a", 64))
	home := filepath.Join(data, installlayout.Generations, generation)
	packaged := filepath.Join(home, "bin", installlayout.Launcher)
	for name, contents := range map[string]string{
		filepath.Join(data, installlayout.Active): generation + "\n",
		filepath.Join(bin, installlayout.Binding): data + "\n",
		packaged: "launcher",
	} {
		if err := os.MkdirAll(filepath.Dir(name), 0o700); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(name, []byte(contents), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	selected, handle, err := installedHome(filepath.Join(bin, installlayout.Launcher))
	if err != nil {
		t.Fatal(err)
	}
	defer handle.Close()
	if selected != home {
		t.Fatalf("selected %q, want %q", selected, home)
	}
	if err := os.WriteFile(filepath.Join(data, installlayout.Active), []byte("..\\unowned\n"), 0o600); err != nil {
		t.Fatal(err)
	}
	if _, _, err := installedHome(filepath.Join(bin, installlayout.Launcher)); err == nil {
		t.Fatal("accepted a path where an active generation name is required")
	}
}
