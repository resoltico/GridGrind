package main

import (
	"bytes"
	"context"
	"encoding/base64"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"regexp"
	"runtime"
	"strings"
	"syscall"
	"time"

	"golang.org/x/sys/unix"
)

// Set by the package producer after verification of the private runtime archive.
var packagePins string

var (
	versionPattern = regexp.MustCompile(`^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?$`)
	shaPattern     = regexp.MustCompile(`^[0-9a-f]{64}$`)
)

func (p packageIdentity) valid() bool {
	target := map[string]string{"amd64": "linux-x64", "arm64": "linux-arm64"}[runtime.GOARCH]
	return target != "" && p.Target == target && len(p.Version) <= 64 && versionPattern.MatchString(p.Version) &&
		p.Archive == "gridgrind-"+p.Version+"-"+target+".tar.gz" && p.ArchiveBytes > 0 && p.ArchiveBytes <= maxArchive &&
		shaPattern.MatchString(p.ArchiveSHA256) && shaPattern.MatchString(p.JarSHA256) && shaPattern.MatchString(p.ManifestSHA256)
}

func verifyHost() error {
	var host unix.Utsname
	if err := unix.Uname(&host); err != nil {
		return err
	}
	expected := map[string]string{"amd64": "x86_64", "arm64": "aarch64"}[runtime.GOARCH]
	if expected == "" || unix.ByteSliceToString(host.Machine[:]) != expected ||
		unix.ByteSliceToString(host.Sysname[:]) != "Linux" {
		return fmt.Errorf("a matching Linux x64 or ARM64 host is required")
	}
	// User-mode emulators can translate uname. Require a matching CPU record
	// from the kernel's procfs as a second witness on the supported Linux hosts.
	cpu, err := os.Open("/proc/cpuinfo")
	if err != nil {
		return err
	}
	defer cpu.Close()
	var fs unix.Statfs_t
	if err := unix.Fstatfs(int(cpu.Fd()), &fs); err != nil || fs.Type != unix.PROC_SUPER_MAGIC {
		return fmt.Errorf("kernel CPU identification is unavailable")
	}
	data, err := io.ReadAll(io.LimitReader(cpu, 65536))
	if err != nil {
		return err
	}
	x64 := bytes.Contains(data, []byte("\nvendor_id\t:"))
	arm64 := bytes.Contains(data, []byte("\nCPU architecture:"))
	if bytes.Contains(data, []byte("VirtualApple")) ||
		(expected == "x86_64" && (!x64 || arm64)) || (expected == "aarch64" && (!arm64 || x64)) {
		return fmt.Errorf("kernel CPU architecture differs from the installer architecture")
	}
	if os.Geteuid() != os.Getuid() || os.Getegid() != os.Getgid() {
		return fmt.Errorf("the installer requires a regular process without elevated effective credentials")
	}
	return nil
}

func (i installation) install(ctx context.Context, scratch string, pins packageIdentity, archive *os.File) error {
	if _, err := os.Lstat(filepath.Join(i.bin, removalJournal)); !errors.Is(err, os.ErrNotExist) {
		return fmt.Errorf("a removal journal exists or cannot be inspected; resume uninstall first")
	}
	current, versions, err := i.state()
	if err != nil {
		return err
	}
	existing, sameVersion := versions[pins.Version]
	if sameVersion && existing != pins {
		return fmt.Errorf("different bytes already own this version")
	}
	name := generationName(pins)
	target := filepath.Join(generations, name, "bin", "gridgrind")
	if target == current.Selector {
		return nil
	}
	if !sameVersion {
		if len(versions) >= maxGenerations {
			return fmt.Errorf("installation generation limit reached")
		}
		imageRoot := "gridgrind-" + pins.Version
		if err := scanArchive(archive, imageRoot, scratch); err != nil {
			return err
		}
		image := filepath.Join(scratch, imageRoot)
		if err := writeCanonical(filepath.Join(image, "receipt"), ownedGeneration{Owner: i.owner(), Package: pins}); err != nil {
			return err
		}
		manifest, err := readManifest(image, pins)
		if err != nil {
			return err
		}
		receiptEntry, err := measure(filepath.Join(image, "receipt"), i.mount, entry{Mode: 0600})
		if err != nil {
			return err
		}
		manifest["receipt"], manifest["."] = receiptEntry, entry{Directory: true, Mode: 0755}
		if _, err := verifyTree(image, i.mount, manifest, false); err != nil {
			return err
		}
		if err := smoke(ctx, image, pins); err != nil {
			return err
		}
		next := inventory{Owner: i.owner(), Selector: target, Entries: make(map[string]entry)}
		for path, entry := range current.Entries {
			next.Entries[path] = entry
		}
		next.Entries["."], next.Entries["generations"] = entry{Directory: true, Mode: 0700}, entry{Directory: true, Mode: 0700}
		for path, entry := range manifest {
			next.Entries[filepath.Join("generations", name, path)] = entry
		}
		if err := writeCanonical(filepath.Join(scratch, "removal-size-check"), journal{Inventory: next, SHA256: strings.Repeat("0", 64)}); err != nil {
			return err
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		if len(current.Entries) == 0 {
			newRoot := filepath.Join(scratch, "ownership")
			if err := os.Mkdir(newRoot, 0700); err != nil {
				return err
			}
			if err := os.Mkdir(filepath.Join(newRoot, "generations"), 0700); err != nil {
				return err
			}
			if err := writeCanonical(filepath.Join(newRoot, "owner"), i.owner()); err != nil {
				return err
			}
			if err := renameAbsent(image, filepath.Join(newRoot, "generations", name)); err != nil {
				return err
			}
			if err := renameAbsent(newRoot, filepath.Join(i.bin, ownershipRoot)); err != nil {
				return err
			}
		} else if err := renameAbsent(image, filepath.Join(i.bin, generations, name)); err != nil {
			return err
		}
	}
	staged := filepath.Join(scratch, commandName)
	if err := os.Symlink(target, staged); err != nil {
		return err
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	actual, err := i.selector()
	if err != nil || actual != current.Selector {
		return fmt.Errorf("public command changed before activation")
	}
	public := filepath.Join(i.bin, commandName)
	if actual == "" {
		return renameAbsent(staged, public)
	}
	return os.Rename(staged, public)
}

type smokeBuffer struct {
	data bytes.Buffer
}

func (b *smokeBuffer) Write(data []byte) (int, error) {
	if b.data.Len()+len(data) > 65536 {
		return 0, fmt.Errorf("version output exceeds its limit")
	}
	return b.data.Write(data)
}

func smoke(ctx context.Context, image string, pins packageIdentity) error {
	ctx, cancel := context.WithTimeout(ctx, 30*time.Second)
	defer cancel()
	process := exec.CommandContext(ctx, filepath.Join(image, "runtime/bin/java"),
		"--illegal-native-access=deny", "--illegal-final-field-mutation=deny", "-jar", filepath.Join(image, "lib/gridgrind.jar"),
		"version", "--format", "structured")
	process.Env = []string{"PATH=/usr/bin:/bin", "LC_ALL=C"}
	var output smokeBuffer
	process.Stdout = &output
	process.Stderr = os.Stderr
	if err := process.Run(); err != nil {
		return fmt.Errorf("private JVM version check: %w", err)
	}
	var version struct {
		Version string `json:"version"`
	}
	if err := json.Unmarshal(output.data.Bytes(), &version); err != nil || version.Version != pins.Version {
		return fmt.Errorf("private JVM version check reported an unexpected release")
	}
	return nil
}

func run(ctx context.Context, archive, bin string, uninstall bool) (err error) {
	if err := verifyHost(); err != nil {
		return err
	}
	home := ""
	useDefault := bin == ""
	if useDefault {
		home = os.Getenv("HOME")
		if err := checkPhysicalPath(home); err != nil || home == "/" {
			return fmt.Errorf("the default installation requires an absolute physical home directory")
		}
		bin = filepath.Join(home, ".local", "bin")
	}
	directory, id, err := openDirectory(bin, home, false)
	if err != nil {
		return err
	}
	if directory != nil {
		defer directory.Close()
		if err := checkDirectory(int(directory.Fd()), true, false); err != nil {
			return err
		}
	}
	if uninstall && directory == nil {
		fmt.Printf("GridGrind is absent from %s.\n", bin)
		return nil
	}

	var pins packageIdentity
	var frozen *os.File
	if !uninstall {
		loader := map[string]string{"amd64": "/lib64/ld-linux-x86-64.so.2", "arm64": "/lib/ld-linux-aarch64.so.1"}[runtime.GOARCH]
		if info, err := os.Stat(loader); err != nil || !info.Mode().IsRegular() {
			return fmt.Errorf("the native glibc loader is required for installation")
		}
		data, err := base64.RawURLEncoding.DecodeString(packagePins)
		if err != nil || json.Unmarshal(data, &pins) != nil || !pins.valid() {
			return fmt.Errorf("invalid release package pins")
		}
		parent := os.TempDir()
		temp, _, tempErr := openIntakeDirectory(parent)
		if tempErr != nil {
			return fmt.Errorf("temporary directory: %w", tempErr)
		}
		defer temp.Close()
		scratch, scratchErr := os.MkdirTemp(parent, stagePrefix)
		if scratchErr != nil {
			return scratchErr
		}
		defer func() { err = errors.Join(err, os.RemoveAll(scratch)) }()
		frozen, err = freezeArchive(archive, filepath.Join(scratch, "archive"), pins)
		if err != nil {
			return err
		}
		defer frozen.Close()
		if err := scanArchive(frozen, "gridgrind-"+pins.Version, ""); err != nil {
			return err
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		if directory == nil {
			directory, id, err = openDirectory(bin, home, true)
			if err != nil {
				return err
			}
			defer directory.Close()
		}
	}

	i := installation{bin: bin, mount: id}
	if err := i.managedNames(); err != nil {
		return err
	}
	lock := filepath.Join(bin, mutationLock)
	if err := os.Mkdir(lock, 0700); err != nil {
		return fmt.Errorf("cannot acquire installer lock %q: %w", lock, err)
	}
	defer func() { err = errors.Join(err, os.Remove(lock)) }()
	scratch, err := os.MkdirTemp(bin, stagePrefix)
	if err != nil {
		return err
	}
	defer func() { err = errors.Join(err, os.RemoveAll(scratch)) }()
	if uninstall {
		if err := i.remove(ctx, scratch); err != nil {
			return err
		}
		fmt.Printf("GridGrind is absent from %s.\n", bin)
		return nil
	}
	if err := i.install(ctx, scratch, pins, frozen); err != nil {
		return err
	}
	command := filepath.Join(bin, commandName)
	fmt.Printf("GridGrind command: %s\n", command)
	if selected, err := exec.LookPath(commandName); err != nil || selected != command {
		fmt.Println("Use the absolute command path above, or put its directory first in your shell's PATH.")
	}
	return nil
}

func main() {
	flags := flag.NewFlagSet("GridGrind installer", flag.ExitOnError)
	archive := flags.String("archive", "", "Matching, locally saved release archive.")
	bin := flags.String("install-dir", "", "Existing absolute bin directory. Defaults to $HOME/.local/bin.")
	uninstall := flags.Bool("uninstall", false, "Remove the verified installation offline.")
	flags.Parse(os.Args[1:])
	if flags.NArg() != 0 || (*archive != "") == *uninstall {
		fmt.Fprintln(os.Stderr, "Specify one installer mode. Run with --help for usage.")
		os.Exit(2)
	}
	unix.Umask(0077)
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt, syscall.SIGTERM)
	defer stop()
	if err := run(ctx, *archive, *bin, *uninstall); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
