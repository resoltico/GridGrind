//go:build darwin || linux

package main

import (
	"errors"
	"io/fs"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"

	"golang.org/x/sys/unix"
)

func physicalTempDir(t *testing.T) string {
	t.Helper()
	root, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	return root
}

func TestProtectedDirectories(t *testing.T) {
	root := physicalTempDir(t)
	path := filepath.Join(root, "first", "second")
	if err := prepareDirectory(path, false); !errors.Is(err, fs.ErrNotExist) {
		t.Fatalf("inspect missing directory = %v", err)
	}
	if _, err := os.Lstat(filepath.Dir(path)); !errors.Is(err, fs.ErrNotExist) {
		t.Fatalf("inspection made a directory: %v", err)
	}
	if err := prepareDirectory(path, true); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(filepath.Dir(path), 0o777); err != nil {
		t.Fatal(err)
	}
	if err := prepareDirectory(path, false); err == nil {
		t.Fatal("accepted directory below a writable ancestor")
	}
	if err := os.Chmod(filepath.Dir(path), 0o700|os.ModeSticky); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(path, 0o777); err != nil {
		t.Fatal(err)
	}
	if err := prepareDirectory(path, false); err == nil {
		t.Fatal("accepted a writable install directory")
	}
	if err := os.Chmod(path, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.Chmod(filepath.Dir(path), 0o777|os.ModeSticky); err != nil {
		t.Fatal(err)
	}
	if err := prepareDirectory(path, false); err != nil {
		t.Fatalf("refused an account-owned child of a trusted sticky ancestor: %v", err)
	}
	alias := filepath.Join(root, "alias")
	if err := os.Symlink(filepath.Dir(path), alias); err != nil {
		t.Fatal(err)
	}
	if err := prepareDirectory(filepath.Join(alias, "second"), false); err == nil {
		t.Fatal("followed a directory symlink")
	}
	if os.Getuid() != 0 {
		if err := prepareDirectory("/usr", false); err == nil {
			t.Fatal("accepted an install directory owned by a different account")
		}
	}
}

func TestUnixInstallLocationLocks(t *testing.T) {
	root := physicalTempDir(t)
	bin := filepath.Join(root, "bin")
	secondParent := filepath.Join(root, "second-parent")
	for _, path := range []string{bin, secondParent} {
		if err := os.Mkdir(path, 0o700); err != nil {
			t.Fatal(err)
		}
	}
	release, err := lockLocations(filepath.Join(bin, "data"), bin)
	if err != nil {
		t.Fatalf("single location should be locked once: %v", err)
	}
	defer release()
	if other, err := lockLocations(filepath.Join(secondParent, "data"), bin); err == nil {
		other()
		t.Fatal("competing installation acquired the same command directory")
	}
	incomplete, err := lockLocations(filepath.Join(secondParent, "data"), "")
	if err != nil {
		t.Fatalf("failed to lock the data parent when no bin directory exists: %v", err)
	}
	incomplete()
}

func TestUnixPublicationAndRemovalBindObjects(t *testing.T) {
	root := physicalTempDir(t)
	oldPath := filepath.Join(root, "current")
	newPath := filepath.Join(root, "next")
	if err := os.Symlink("first", oldPath); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink("second", newPath); err != nil {
		t.Fatal(err)
	}
	owned, err := fileIdentity(oldPath)
	if err != nil {
		t.Fatal(err)
	}
	next, err := fileIdentity(newPath)
	if err != nil {
		t.Fatal(err)
	}
	if err := publishPath(newPath, oldPath, false); !errors.Is(err, fs.ErrExist) {
		t.Fatalf("publication must refuse an occupied destination: %v", err)
	}
	if err := publishPath(newPath, oldPath, true); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(oldPath, owned); err == nil {
		t.Fatal("removed a replacement object with the previous object's receipt")
	}
	if got, err := os.Readlink(oldPath); err != nil || got != "second" {
		t.Fatalf("replacement was altered: %q, %v", got, err)
	}
	if err := removeOwned(oldPath, next); err != nil {
		t.Fatal(err)
	}
	if _, err := os.Lstat(oldPath); !errors.Is(err, fs.ErrNotExist) {
		t.Fatalf("owned entry was not removed: %v", err)
	}

	dir := filepath.Join(root, "owned")
	if err := os.Mkdir(dir, 0o700); err != nil {
		t.Fatal(err)
	}
	id, err := fileIdentity(dir)
	if err != nil {
		t.Fatal(err)
	}
	nested := filepath.Join(dir, "foreign")
	if err := os.WriteFile(nested, []byte("my data"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := removeOwned(dir, id); err == nil {
		t.Fatal("removed a nonempty directory")
	}
	if data, err := os.ReadFile(nested); err != nil || string(data) != "my data" {
		t.Fatalf("foreign file was altered: %q, %v", data, err)
	}
}

func TestUnixArchiveSourceRefusesPipe(t *testing.T) {
	pipe := filepath.Join(physicalTempDir(t), "archive")
	if err := unix.Mkfifo(pipe, 0o600); err != nil {
		t.Fatal(err)
	}
	if archive, err := openArchiveSource(pipe); err == nil {
		archive.Close()
		t.Fatal("accepted input from a named pipe")
	}
}

func shellTestHome(t *testing.T) string {
	t.Helper()
	home := physicalTempDir(t)
	if err := os.WriteFile(filepath.Join(home, ".hushlogin"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	return home
}

func TestUnixPathHintResolvesFromFreshShell(t *testing.T) {
	type startup struct {
		name, shell, profile string
		flags                []string
	}
	cases := []startup{
		{"bash-interactive", "/bin/bash", ".bashrc", []string{"-ic"}},
		{"bash-login", "/bin/bash", ".profile", []string{"-lic"}},
		{"bash-login-with-bash-login", "/bin/bash", ".bash_login", []string{"-lic"}},
		{"bash-login-with-bash-profile", "/bin/bash", ".bash_profile", []string{"-lic"}},
	}
	if runtime.GOOS == "darwin" {
		cases = append(cases,
			startup{"zsh-interactive", "/bin/zsh", ".zshrc", []string{"-ic"}},
			startup{"zsh-interactive-login", "/bin/zsh", ".zshrc", []string{"-lic"}},
			startup{"zsh-login", "/bin/zsh", ".zprofile", []string{"-lc"}},
		)
	}
	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			home := shellTestHome(t)
			bin := filepath.Join(home, "a b's $bin")
			if err := os.Mkdir(bin, 0o700); err != nil {
				t.Fatal(err)
			}
			launcher := filepath.Join(bin, "gridgrind")
			if err := os.WriteFile(launcher, []byte("#!/bin/sh\nexit 0\n"), 0o700); err != nil {
				t.Fatal(err)
			}
			t.Setenv("HOME", home)
			t.Setenv("SHELL", tc.shell)
			t.Setenv("PATH", "/usr/bin:/bin")
			profile := filepath.Join(home, tc.profile)
			if tc.profile == ".bash_profile" || tc.profile == ".bash_login" {
				if err := os.WriteFile(profile, nil, 0o600); err != nil {
					t.Fatal(err)
				}
			}
			hint := pathHint(bin)
			instructions, line, ok := strings.Cut(hint, "\n")
			if !ok || !strings.Contains(instructions, "~/"+tc.profile) {
				t.Fatalf("hint does not identify %s: %q", tc.profile, hint)
			}
			if err := os.WriteFile(profile, []byte(line+"\n"), 0o600); err != nil {
				t.Fatal(err)
			}
			command := exec.Command(tc.shell, append(tc.flags, "command -v gridgrind")...)
			command.Env = []string{"HOME=" + home, "PATH=/usr/bin:/bin", "SHELL=" + tc.shell}
			output, err := command.Output()
			if err != nil {
				t.Fatalf("fresh shell did not resolve gridgrind: %v", err)
			}
			if got := strings.TrimSpace(string(output)); got != launcher {
				t.Fatalf("resolved %q, want %q", got, launcher)
			}
		})
	}
}

func TestUnixPathHintPutsInstalledLauncherBeforeAnotherCommand(t *testing.T) {
	root := shellTestHome(t)
	first := filepath.Join(root, "previous installation")
	bin := filepath.Join(root, "GridGrind bin")
	for _, dir := range []string{first, bin} {
		if err := os.Mkdir(dir, 0o700); err != nil {
			t.Fatal(err)
		}
		if err := os.WriteFile(filepath.Join(dir, "gridgrind"), []byte("#!/bin/sh\nexit 0\n"), 0o700); err != nil {
			t.Fatal(err)
		}
	}
	path := first + ":" + bin + ":/usr/bin:/bin"
	t.Setenv("HOME", root)
	t.Setenv("SHELL", "/bin/bash")
	t.Setenv("PATH", path)
	resolve := func(script string) string {
		t.Helper()
		command := exec.Command("/bin/bash", "--noprofile", "--norc", "-c", script+"\ncommand -v gridgrind")
		command.Env = []string{"HOME=" + root, "PATH=" + path}
		output, err := command.CombinedOutput()
		if err != nil {
			t.Fatalf("resolve gridgrind: %q, %v", output, err)
		}
		return strings.TrimSpace(string(output))
	}
	if got := resolve(""); got != filepath.Join(first, "gridgrind") {
		t.Fatalf("shadowing fixture resolves %q", got)
	}
	_, line, ok := strings.Cut(pathHint(bin), "\n")
	if !ok {
		t.Fatal("missing PATH guidance for a shadowed installation")
	}
	if got, want := resolve(line), filepath.Join(bin, "gridgrind"); got != want {
		t.Fatalf("PATH guidance resolves %q, want %q", got, want)
	}
}

func TestUnixPathHints(t *testing.T) {
	root := physicalTempDir(t)
	bin := filepath.Join(root, "a b's")
	t.Setenv("HOME", root)
	t.Setenv("SHELL", "/bin/zsh")
	t.Setenv("PATH", "/usr/bin")
	want := "export PATH=" + shellQuote(bin) + ":\"$PATH\""
	if got := pathHint(bin); !strings.Contains(got, "~/.zprofile") || !strings.HasSuffix(got, want) ||
		!strings.Contains(got, "a b'\\''s") {
		t.Fatalf("zsh hint = %q", got)
	}
	t.Setenv("SHELL", "/bin/bash")
	if got := pathHint(bin); !strings.Contains(got, "~/.profile") || !strings.HasSuffix(got, want) {
		t.Fatalf("bash hint = %q", got)
	}
	if err := os.WriteFile(filepath.Join(root, ".bash_profile"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	if got := pathHint(bin); !strings.Contains(got, "~/.bash_profile") {
		t.Fatalf("bash hint should use the existing profile: %q", got)
	}
	t.Setenv("SHELL", "/usr/bin/fish")
	t.Setenv("XDG_CONFIG_HOME", filepath.Join(root, "config"))
	if got := pathHint(bin); !strings.Contains(got, filepath.Join(root, "config", "fish", "config.fish")) ||
		!strings.HasSuffix(got, "fish_add_path --path --prepend --move "+fishQuote(bin)) {
		t.Fatalf("fish hint = %q", got)
	}
	if got := fishQuote(`a\b'c`); got != `'a\\b\'c'` {
		t.Fatalf("fish path quoting changed backslashes or quotes: %q", got)
	}
	if got := pathHint(filepath.Join(root, "dir:a")); !strings.Contains(got, "absolute path") {
		t.Fatalf("path separator fallback = %q", got)
	}
	if err := os.Mkdir(bin, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(bin, "gridgrind"), []byte("#!/bin/sh\nexit 0\n"), 0o700); err != nil {
		t.Fatal(err)
	}
	alias := filepath.Join(root, "linked bin")
	if err := os.Symlink(bin, alias); err != nil {
		t.Fatal(err)
	}
	first := filepath.Join(root, "earlier bin")
	if err := os.Mkdir(first, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(first, "gridgrind"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("PATH", first+":"+alias)
	if got := pathHint(bin); got != "" {
		t.Fatalf("gave a hint even though PATH resolves to the installed command: %q", got)
	}
}
