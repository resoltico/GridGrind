package main

import (
	"archive/tar"
	"bufio"
	"bytes"
	"compress/gzip"
	"context"
	"crypto/sha256"
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"testing"
	"time"

	"golang.org/x/sys/unix"
)

const recoveryWorker = "gridgrind-recovery-worker"

// Re-exec the test binary to run the real installer in a process the parent can kill.
func TestMain(m *testing.M) {
	if len(os.Args) == 7 && os.Args[1] == recoveryWorker {
		phase, bin, archive, witness := os.Args[2], os.Args[3], os.Args[4], os.Args[6]
		packagePins = os.Args[5]
		unix.Umask(0o077)
		ctx := recoveryPause{Context: context.Background(), phase: phase, bin: bin, witness: witness}
		if err := run(ctx, archive, bin, archive == ""); err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
		os.Exit(0)
	}
	os.Exit(m.Run())
}

// Use the existing cancellation boundary to pause in the test child. Match
// observable transaction state so a reordered or missing boundary fails the test.
type recoveryPause struct {
	context.Context
	phase, bin, witness string
}

func (c recoveryPause) Err() error {
	ready := false
	switch c.phase {
	case "activation":
		links, err := filepath.Glob(filepath.Join(c.bin, stagePrefix+"*", commandName))
		ready = err == nil && len(links) == 1
	case "removal":
		_, selector := os.Lstat(filepath.Join(c.bin, commandName))
		_, owner := os.Lstat(filepath.Join(c.bin, ownerFile))
		_, journal := os.Lstat(filepath.Join(c.bin, removalJournal))
		_, payload := os.Lstat(c.witness)
		generation := filepath.Dir(filepath.Dir(c.witness))
		_, java := os.Lstat(filepath.Join(generation, "runtime", "bin", "java"))
		ready = errors.Is(selector, os.ErrNotExist) && errors.Is(owner, os.ErrNotExist) &&
			errors.Is(java, os.ErrNotExist) && journal == nil && payload == nil
	}
	if ready {
		fmt.Println("paused " + c.phase)
		time.Sleep(time.Minute)
		return errors.New("test worker was not killed at the recovery boundary")
	}
	return c.Context.Err()
}

type recoveryPackage struct {
	name, pins, generation string
}

func recoveryArchive(t *testing.T, parent, version string) recoveryPackage {
	t.Helper()
	fixtureJar := "fixture application " + version
	checksum := func(data string) string { return fmt.Sprintf("%x", sha256.Sum256([]byte(data))) }
	target := map[string]string{"amd64": "linux-x64", "arm64": "linux-arm64"}[runtime.GOARCH]
	entries := []struct {
		name, body string
		mode       int64
	}{
		{"bin", "", 0755},
		{"bin/gridgrind", "#!/bin/sh\nprintf '%s\\n' '" + version + "'\n", 0755},
		{"lib", "", 0755},
		{"lib/gridgrind.jar", fixtureJar, 0644},
		{"runtime", "", 0755},
		{"runtime/bin", "", 0755},
		{"runtime/bin/java", "#!/bin/sh\nprintf '%s\\n' '{\"version\":\"" + version + "\"}'\n", 0755},
	}
	manifestEntries := map[string][]any{}
	for _, item := range entries {
		if item.body == "" {
			manifestEntries[item.name] = []any{"d", item.mode}
		} else {
			manifestEntries[item.name] = []any{"f", item.mode, len(item.body), checksum(item.body)}
		}
	}
	manifest, err := json.Marshal(map[string]any{"schema": "gridgrind-portable-linux-1", "version": version,
		"target": target, "jarSha256": checksum(fixtureJar), "entries": manifestEntries})
	recoveryOK(t, err)
	var compressed bytes.Buffer
	zip := gzip.NewWriter(&compressed)
	archive := tar.NewWriter(zip)
	root := "gridgrind-" + version
	recoveryOK(t, archive.WriteHeader(&tar.Header{Name: root, Mode: 0755, Typeflag: tar.TypeDir, Format: tar.FormatUSTAR}))
	for _, item := range entries {
		kind := byte(tar.TypeReg)
		if item.body == "" {
			kind = tar.TypeDir
		}
		recoveryOK(t, archive.WriteHeader(&tar.Header{Name: root + "/" + item.name, Mode: item.mode,
			Size: int64(len(item.body)), Typeflag: kind, Format: tar.FormatUSTAR}))
		_, err := archive.Write([]byte(item.body))
		recoveryOK(t, err)
	}
	recoveryOK(t, archive.WriteHeader(&tar.Header{Name: root + "/manifest", Mode: 0644,
		Size: int64(len(manifest)), Typeflag: tar.TypeReg, Format: tar.FormatUSTAR}))
	_, err = archive.Write(manifest)
	recoveryOK(t, err)
	recoveryOK(t, archive.Close())
	recoveryOK(t, zip.Close())
	name := root + "-" + target + ".tar.gz"
	file := filepath.Join(parent, name)
	recoveryOK(t, os.WriteFile(file, compressed.Bytes(), 0600))
	sha := fmt.Sprintf("%x", sha256.Sum256(compressed.Bytes()))
	data, err := json.Marshal(packageIdentity{Version: version, Target: target, Archive: name,
		ArchiveSHA256: sha, ArchiveBytes: int64(compressed.Len()), ManifestSHA256: checksum(string(manifest)),
		JarSHA256: checksum(fixtureJar)})
	recoveryOK(t, err)
	return recoveryPackage{file, base64.RawURLEncoding.EncodeToString(data), version + "-" + sha}
}

func recoveryBin(t *testing.T) (string, string) {
	t.Helper()
	parent := t.TempDir()
	var stat unix.Statfs_t
	recoveryOK(t, unix.Statfs(parent, &stat))
	if stat.Type != unix.EXT4_SUPER_MAGIC {
		t.Skipf("hard-kill recovery needs TMPDIR on real local ext4, found filesystem %#x", stat.Type)
	}
	bin := filepath.Join(parent, "bin")
	recoveryOK(t, os.Mkdir(bin, 0700))
	folder, _, err := openDirectory(bin, "", false)
	recoveryOK(t, err)
	recoveryOK(t, folder.Close())
	t.Setenv("TMPDIR", parent)
	t.Logf("exercising native Linux %s on qualified local ext4", runtime.GOARCH)
	return parent, bin
}

func recoveryCommand(t *testing.T, phase, bin, witness string, fixture recoveryPackage) *exec.Cmd {
	t.Helper()
	ctx, cancel := context.WithTimeout(context.Background(), 20*time.Second)
	t.Cleanup(cancel)
	executable, err := os.Executable()
	recoveryOK(t, err)
	return exec.CommandContext(ctx, executable, recoveryWorker, phase, bin, fixture.name, fixture.pins, witness)
}

func recoveryRun(t *testing.T, bin string, fixture recoveryPackage, refusal string) {
	t.Helper()
	output, err := recoveryCommand(t, "run", bin, "", fixture).CombinedOutput()
	if refusal == "" {
		if err != nil {
			t.Fatalf("installer failed: %v\n%s", err, output)
		}
		return
	}
	var exit *exec.ExitError
	if !errors.As(err, &exit) || exit.ExitCode() != 1 || !strings.Contains(string(output), refusal) {
		t.Fatalf("expected refusal %q, got %v\n%s", refusal, err, output)
	}
}

func pauseRecoveryWorker(t *testing.T, phase, bin, witness string, fixture recoveryPackage) func() {
	t.Helper()
	cmd := recoveryCommand(t, phase, bin, witness, fixture)
	pipe, err := cmd.StdoutPipe()
	recoveryOK(t, err)
	var stderr bytes.Buffer
	cmd.Stderr = &stderr
	recoveryOK(t, cmd.Start())
	waited := false
	t.Cleanup(func() {
		if !waited {
			_ = cmd.Process.Kill()
			_ = cmd.Wait()
		}
	})
	if line, err := bufio.NewReader(pipe).ReadString('\n'); err != nil || line != "paused "+phase+"\n" {
		_ = cmd.Process.Kill()
		waitErr := cmd.Wait()
		waited = true
		t.Fatalf("worker missed %s boundary: %q, read %v, wait %v\n%s", phase, line, err, waitErr, &stderr)
	}
	return func() {
		t.Helper()
		recoveryOK(t, cmd.Process.Kill())
		err := cmd.Wait()
		waited = true
		var exit *exec.ExitError
		if !errors.As(err, &exit) || exit.Sys().(syscall.WaitStatus).Signal() != syscall.SIGKILL {
			t.Fatalf("worker did not die by SIGKILL at %s: %v\n%s", phase, err, &stderr)
		}
	}
}

func removeStaleRecoveryLock(t *testing.T, bin string) {
	t.Helper()
	lock := filepath.Join(bin, mutationLock)
	children, err := os.ReadDir(lock)
	recoveryOK(t, err)
	if len(children) != 0 {
		t.Fatal("the stale installer lock must be empty")
	}
	// This is the documented scoped recovery, after proving the writer is dead.
	recoveryOK(t, unix.Rmdir(lock))
}

func recoveryOK(t *testing.T, err error) {
	t.Helper()
	if err != nil {
		t.Fatal(err)
	}
}

func recoveryAbsent(t *testing.T, path string) {
	t.Helper()
	if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("expected %q to be absent: %v", path, err)
	}
}

func recoveryBytes(t *testing.T, path, expected string) {
	t.Helper()
	data, err := os.ReadFile(path)
	recoveryOK(t, err)
	if string(data) != expected {
		t.Fatalf("unexpected bytes at %q", path)
	}
}

func recoveryLaunch(t *testing.T, command, version string) {
	t.Helper()
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	if output, err := exec.CommandContext(ctx, command).CombinedOutput(); err != nil || string(output) != version+"\n" {
		t.Fatalf("expected active fixture %s, got %q: %v", version, output, err)
	}
}

func TestHardKillBeforeActivationOnExt4(t *testing.T) {
	parent, bin := recoveryBin(t)
	old := recoveryArchive(t, parent, "1.0.0")
	update := recoveryArchive(t, parent, "1.1.0")
	caller := filepath.Join(bin, "caller.txt")
	recoveryOK(t, os.WriteFile(caller, []byte("keep"), 0600))
	recoveryRun(t, bin, old, "")
	public := filepath.Join(bin, commandName)
	oldTarget, err := os.Readlink(public)
	recoveryOK(t, err)
	if oldTarget != filepath.Join(generations, old.generation, "bin", commandName) {
		t.Fatalf("initial selector does not identify the old generation: %q", oldTarget)
	}

	kill := pauseRecoveryWorker(t, "activation", bin, "", update)
	newPath := filepath.Join(bin, generations, update.generation)
	recoveryBytes(t, filepath.Join(newPath, "lib", "gridgrind.jar"), "fixture application 1.1.0")
	staged, err := os.Stat(newPath)
	recoveryOK(t, err)
	recoveryRun(t, bin, recoveryPackage{}, "cannot acquire installer lock")
	if active, err := os.Readlink(public); err != nil || active != oldTarget {
		t.Fatalf("active selector changed before publication: %q, %v", active, err)
	}
	kill()
	recoveryRun(t, bin, update, "cannot acquire installer lock")
	if active, err := os.Readlink(public); err != nil || active != oldTarget {
		t.Fatalf("active selector changed after killing the updater: %q, %v", active, err)
	}
	recoveryLaunch(t, public, "1.0.0")

	removeStaleRecoveryLock(t, bin)
	recoveryRun(t, bin, update, "")
	if active, err := os.Readlink(public); err != nil || active != filepath.Join(generations, update.generation, "bin", commandName) {
		t.Fatalf("recovery did not activate the verified generation: %q, %v", active, err)
	}
	resumed, err := os.Stat(newPath)
	recoveryOK(t, err)
	if !os.SameFile(staged, resumed) {
		t.Fatal("recovery replaced the already verified generation")
	}
	recoveryLaunch(t, public, "1.1.0")
	recoveryBytes(t, filepath.Join(bin, generations, old.generation, "lib", "gridgrind.jar"),
		"fixture application 1.0.0")
	recoveryBytes(t, caller, "keep")
	recoveryAbsent(t, filepath.Join(bin, mutationLock))
}

func TestHardKillDuringRemovalOnExt4(t *testing.T) {
	parent, bin := recoveryBin(t)
	fixture := recoveryArchive(t, parent, "1.0.0")
	recoveryRun(t, bin, fixture, "")
	recoveryOK(t, os.Remove(fixture.name))
	caller := filepath.Join(bin, "caller.txt")
	recoveryOK(t, os.WriteFile(caller, []byte("keep"), 0600))
	installed := filepath.Join(bin, generations, fixture.generation)
	payload := filepath.Join(installed, "lib", "gridgrind.jar")

	kill := pauseRecoveryWorker(t, "removal", bin, payload, recoveryPackage{})
	journal := filepath.Join(bin, removalJournal)
	recoveryAbsent(t, filepath.Join(bin, commandName))
	recoveryAbsent(t, filepath.Join(bin, ownerFile))
	recoveryAbsent(t, filepath.Join(installed, "runtime", "bin", "java"))
	saved, err := os.ReadFile(journal)
	recoveryOK(t, err)
	if len(saved) == 0 {
		t.Fatal("the published removal journal is empty")
	}
	recoveryRun(t, bin, recoveryPackage{}, "cannot acquire installer lock")
	kill()
	recoveryRun(t, bin, recoveryPackage{}, "cannot acquire installer lock")
	recoveryBytes(t, journal, string(saved))

	removeStaleRecoveryLock(t, bin)
	foreign := filepath.Join(bin, ownershipRoot, "foreign.txt")
	recoveryOK(t, os.WriteFile(foreign, []byte("unknown"), 0600))
	recoveryRun(t, bin, recoveryPackage{}, "unexpected installation entry")
	recoveryBytes(t, foreign, "unknown")
	recoveryBytes(t, payload, "fixture application 1.0.0")
	recoveryBytes(t, journal, string(saved))
	recoveryOK(t, os.Remove(foreign))

	recoveryRun(t, bin, recoveryPackage{}, "")
	recoveryRun(t, bin, recoveryPackage{}, "")
	for _, name := range []string{commandName, ownershipRoot, removalJournal, mutationLock} {
		recoveryAbsent(t, filepath.Join(bin, name))
	}
	recoveryBytes(t, caller, "keep")
}
