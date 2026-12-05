package main

import (
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"unsafe"

	"golang.org/x/sys/windows"
	"gridgrind/windows-archive/internal/installlayout"
)

func TestNativeExecutablePELayout(t *testing.T) {
	name, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(name)
	if err != nil {
		t.Fatal(err)
	}
	machine := map[string]uint16{"amd64": 0x8664, "arm64": 0xaa64}[runtime.GOARCH]
	members := packageMembers(machine)
	members[2].data = data
	if err := check(zipBytes(t, members), machine, jar); err != nil {
		t.Fatal(err)
	}
}

func privateTestParent(t *testing.T) string {
	t.Helper()
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		t.Fatal(err)
	}
	sid := user.User.Sid.String()
	security, err := windows.SecurityDescriptorFromString("O:" + sid + "D:P(A;OICI;FA;;;" + sid + ")(A;OICI;FA;;;SY)")
	if err != nil {
		t.Fatal(err)
	}
	directory := filepath.Join(t.TempDir(), "owned")
	destination, err := windows.UTF16PtrFromString(directory)
	if err != nil {
		t.Fatal(err)
	}
	attrs := windows.SecurityAttributes{SecurityDescriptor: security}
	attrs.Length = uint32(unsafe.Sizeof(attrs))
	if err := windows.CreateDirectory(destination, &attrs); err != nil {
		t.Fatal(err)
	}
	return directory
}

func TestDefaultParentCreatesOnlyForInstall(t *testing.T) {
	base := privateTestParent(t)
	if empty, err := appDataInstallParent(base, false); err != nil || empty != "" {
		t.Fatalf("uninstall lookup created a default path: %q, %v", empty, err)
	}
	want := filepath.Join(base, "Programs", "GridGrind", "bin")
	if installed, err := appDataInstallParent(base, true); err != nil || installed != want {
		t.Fatalf("default installation parent is %q, want %q: %v", installed, want, err)
	}
	if installed, err := appDataInstallParent(base, false); err != nil || installed != want {
		t.Fatalf("default uninstall parent is %q, want %q: %v", installed, want, err)
	}
}

func TestSealedInstallerLifecycleOnNativeNTFS(t *testing.T) {
	directory := privateTestParent(t)
	oldPins := packagePins
	defer func() { packagePins = oldPins }()
	install := func(version string, different bool) error {
		t.Helper()
		return installFixture(t, directory, version, different)
	}
	for _, version := range []string{"1.0.0", "1.0.0", "1.1.0", "1.0.0"} {
		if err := install(version, false); err != nil {
			t.Fatal(err)
		}
		active, err := os.ReadFile(filepath.Join(directory, installlayout.State, installlayout.Active))
		if err != nil || string(active) != installlayout.Generation(version)+"\n" {
			t.Fatalf("active generation is %q, want %q: %v", active, version, err)
		}
	}
	if err := install("1.1.0", true); err == nil || !strings.Contains(err.Error(), "different bytes") {
		t.Fatalf("same-version conflict returned %v", err)
	}
	launcher := filepath.Join(directory, installlayout.Launcher)
	if output, err := exec.Command(launcher, "-test.run=^$").CombinedOutput(); err != nil {
		t.Fatalf("starting installed executable: %v\n%s", err, output)
	}
	installedJar := filepath.Join(directory, installlayout.State, installlayout.Generations, root, "lib", "gridgrind.jar")
	keep := filepath.Join(directory, "caller-owned.txt")
	if err := os.WriteFile(keep, []byte("keep"), 0o600); err != nil {
		t.Fatal(err)
	}
	uninstall := func() error { return run([]string{"uninstall", "-install-dir", directory}, io.Discard) }
	if err := os.WriteFile(installedJar, []byte("changed"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := uninstall(); err == nil || !strings.Contains(err.Error(), "bytes changed") {
		t.Fatalf("tampered uninstall returned %v", err)
	}
	if err := os.WriteFile(installedJar, jar, 0o600); err != nil {
		t.Fatal(err)
	}
	stream := installedJar + ":caller-notes"
	if err := os.WriteFile(stream, []byte("keep these notes"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := uninstall(); err == nil || !strings.Contains(err.Error(), "data stream") {
		t.Fatalf("uninstall with a caller stream returned %v", err)
	}
	if data, err := os.ReadFile(stream); err != nil || string(data) != "keep these notes" {
		t.Fatalf("caller stream was removed or changed: %q, %v", data, err)
	}
	if err := os.Remove(stream); err != nil {
		t.Fatal(err)
	}
	p, err := windows.UTF16PtrFromString(launcher)
	if err != nil {
		t.Fatal(err)
	}
	held, err := windows.CreateFile(p, windows.GENERIC_READ, windows.FILE_SHARE_READ, nil, windows.OPEN_EXISTING, 0, 0)
	if err != nil {
		t.Fatal(err)
	}
	blocked := uninstall()
	windows.CloseHandle(held)
	if blocked == nil {
		t.Fatal("uninstall deleted a file held open without delete sharing")
	}
	if _, err := os.Stat(filepath.Join(directory, installlayout.Removal)); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preflight refusal created a removal journal: %v", err)
	}
	if err := withParent(directory, func(parent windows.Handle, key directoryKey, sid *windows.SID, _ *windows.SECURITY_DESCRIPTOR) error {
		snapshot, err := readSnapshot(parent, key, sid)
		if err != nil {
			return err
		}
		bound, err := bindOwned(parent, snapshot.Entries, false, false)
		if err != nil {
			return err
		}
		defer closeStage(bound, false)
		entries, err := pinRemovalEntries(snapshot.Entries, bound)
		if err != nil {
			return err
		}
		data, err := removalBytes(removalPlan{snapshot.Owner, entries})
		if err != nil {
			return err
		}
		return atomicFile(parent, parent, installlayout.Removal, data, false)
	}); err != nil {
		t.Fatal(err)
	}
	if err := os.Remove(installedJar); err != nil {
		t.Fatal(err)
	}
	if err := install("1.1.0", false); err == nil || !strings.Contains(err.Error(), "interrupted") {
		t.Fatalf("installer ignored the removal journal: %v", err)
	}
	savedLauncher := filepath.Join(directory, "caller-temporary.exe")
	if err := os.Rename(launcher, savedLauncher); err != nil {
		t.Fatal(err)
	}
	data, err := os.ReadFile(savedLauncher)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(launcher, data, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := uninstall(); err == nil || !strings.Contains(err.Error(), "object was replaced") {
		t.Fatalf("same-byte replacement returned %v", err)
	}
	if err := os.Remove(launcher); err != nil {
		t.Fatal(err)
	}
	if err := os.Rename(savedLauncher, launcher); err != nil {
		t.Fatal(err)
	}
	if err := uninstall(); err != nil {
		t.Fatal(err)
	}
	if err := uninstall(); err != nil {
		t.Fatalf("uninstall was not idempotent: %v", err)
	}
	remaining, err := os.ReadDir(directory)
	if err != nil || len(remaining) != 1 || remaining[0].Name() != filepath.Base(keep) {
		t.Fatalf("uninstall did not preserve exactly the caller file: %v, %v", remaining, err)
	}
}

func installFixture(t *testing.T, directory, version string, different bool) error {
	t.Helper()
	target := map[string]string{"amd64": "windows-x64", "arm64": "windows-arm64"}[runtime.GOARCH]
	machine := (identity{Target: target}).machine()
	members := packageMembers(machine)
	for index := range members {
		members[index].name = installlayout.Generation(version) + strings.TrimPrefix(members[index].name, root)
	}
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	members[2].data, err = os.ReadFile(self)
	if err != nil {
		t.Fatal(err)
	}
	if different {
		members = append(members, archiveMember{name: installlayout.Generation(version) + "/extra", mode: 0o644, data: []byte("different")})
	}
	archive := zipBytes(t, members)
	archivePath := filepath.Join(t.TempDir(), "trial.zip")
	if err := os.WriteFile(archivePath, archive, 0o600); err != nil {
		t.Fatal(err)
	}
	pins := identity{target, version, int64(len(archive)), fmt.Sprintf("%x", sha256.Sum256(archive)), fmt.Sprintf("%x", sha256.Sum256(jar))}
	encoded, err := json.Marshal(pins)
	if err != nil {
		t.Fatal(err)
	}
	packagePins = string(encoded)
	return run([]string{"install", "-archive", archivePath, "-install-dir", directory}, io.Discard)
}

func TestSealedWorkbook(t *testing.T) {
	installer := os.Getenv("GRIDGRIND_QUALIFIED_INSTALLER")
	archive := os.Getenv("GRIDGRIND_QUALIFIED_ARCHIVE")
	if installer == "" {
		t.Skip("requires the pinned candidate JVM and retained JAR from qualify_workbook.py")
	}
	directory := privateTestParent(t)
	command := exec.Command(installer, "install", "-archive", archive, "-install-dir", directory)
	output, err := command.CombinedOutput()
	if err != nil {
		t.Fatalf("installing the workbook application: %v\n%s", err, output)
	}
	launcher := strings.TrimSpace(string(output))
	workspace := t.TempDir()
	request := filepath.Join(workspace, "request.json")
	grant := filepath.Join(workspace, "grant.json")
	if err := os.WriteFile(request, []byte(`{
  "protocolVersion":1,"source":{"type":"NEW"},"persistence":{"type":"NONE"},
  "steps":[
    {"stepId":"create","target":{"type":"SHEET_BY_NAME","name":"Native"},"action":{"type":"ENSURE_SHEET"}},
    {"stepId":"summary","target":{"type":"SHEET_BY_NAME","name":"Native"},"query":{"type":"GET_SHEET_SUMMARY"}}
  ]}`), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(grant, []byte(`{
  "maxInputSnapshotBytes":0,"readableResources":[],"operationIds":["ENSURE_SHEET","GET_SHEET_SUMMARY"],
  "targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":{"type":"NONE"},
  "allowedSecretReferences":[],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}`), 0o600); err != nil {
		t.Fatal(err)
	}
	command = exec.Command(launcher, "run", "--request", filepath.Base(request), "--grant", filepath.Base(grant))
	command.Dir = workspace
	var diagnostics bytes.Buffer
	command.Stderr = &diagnostics
	output, err = command.Output()
	if err != nil {
		t.Fatalf("running an installed Windows workbook: %v\n%s\n%s", err, output, &diagnostics)
	}
	var result struct {
		Inspections []struct {
			StepID string `json:"stepId"`
			Sheet  struct {
				Name string `json:"sheetName"`
			} `json:"sheet"`
		} `json:"inspections"`
	}
	if err := json.Unmarshal(output, &result); err != nil || len(result.Inspections) != 1 ||
		result.Inspections[0].StepID != "summary" || result.Inspections[0].Sheet.Name != "Native" {
		t.Fatalf("unexpected workbook observation: %v\n%s", err, output)
	}
	qualifyFiles(t, launcher, workspace)
	output, err = exec.Command(installer, "uninstall", "-install-dir", directory).CombinedOutput()
	if err != nil {
		t.Fatalf("uninstalling the installed Windows workbook application: %v\n%s", err, output)
	}
	if _, err := os.Stat(launcher); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the public command survived uninstall: %v", err)
	}
	if _, err := os.Stat(filepath.Join(workspace, "output", "native.xlsx")); err != nil {
		t.Fatalf("the caller's workbook was lost on uninstall: %v", err)
	}
}

func qualifyFiles(t *testing.T, launcher, workspace string) {
	t.Helper()
	file := filepath.Join(workspace, "output", "native.xlsx")
	run := func(source, persistence, steps, readable, publication string, wantSuccess bool) map[string]any {
		t.Helper()
		request := fmt.Sprintf("{\"protocolVersion\":1,\"source\":%s,\"persistence\":%s,\"steps\":%s}", source, persistence, steps)
		grant := fmt.Sprintf(
			`{"maxInputSnapshotBytes":1048576,"readableResources":%s,"operationIds":["ENSURE_SHEET","GET_SHEET_SUMMARY"],
"targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":%s,
"allowedSecretReferences":[],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}`, readable, publication)
		for path, content := range map[string]string{"request.json": request, "grant.json": grant} {
			if err := os.WriteFile(filepath.Join(workspace, path), []byte(content), 0o600); err != nil {
				t.Fatal(err)
			}
		}
		command := exec.Command(launcher, "run", "--request", "request.json", "--grant", "grant.json")
		command.Dir = workspace
		var diagnostics bytes.Buffer
		command.Stderr = &diagnostics
		output, err := command.Output()
		if (err == nil) != wantSuccess {
			t.Fatalf("workbook execution: %v\n%s\n%s", err, output, &diagnostics)
		}
		var result map[string]any
		if err := json.Unmarshal(output, &result); err != nil {
			t.Fatalf("invalid workbook result: %v\n%s", err, output)
		}
		return result
	}
	save := func(sheet, collision string, expect bool) {
		steps := fmt.Sprintf(`[{"stepId":"create","target":{"type":"SHEET_BY_NAME","name":%q},"action":{"type":"ENSURE_SHEET"}}]`, sheet)
		authority := fmt.Sprintf(`{"type":"SAVE_AS","path":%q,"ifExists":%q}`, file, collision)
		persistence := fmt.Sprintf(`{"type":"SAVE_AS","path":"output/native.xlsx","ifExists":%q}`, collision)
		result := run(`{"type":"NEW"}`, persistence, steps, "[]", authority, expect)
		if expect {
			persistence, _ := result["persistence"].(map[string]any)
			published, _ := persistence["publication"].(map[string]any)
			flush, _ := published["durability"].(map[string]any)
			if published["status"] != "PUBLISHED" || flush["type"] != "FILE_SYNCED_DIRECTORY_UNESTABLISHED" {
				t.Fatalf("workbook wasn't published: %v", result)
			}
		}
	}
	read := func(sheet string) {
		steps := fmt.Sprintf(`[{"stepId":"inspect","target":{"type":"SHEET_BY_NAME","name":%q},"query":{"type":"GET_SHEET_SUMMARY"}}]`, sheet)
		readable := fmt.Sprintf(`[{"type":"FILE","path":%q}]`, file)
		result := run(`{"type":"EXISTING","path":"output/native.xlsx"}`, `{"type":"NONE"}`, steps, readable, `{"type":"NONE"}`, true)
		inspections, _ := result["inspections"].([]any)
		if result["status"] != "SUCCEEDED" || len(inspections) != 1 {
			t.Fatalf("workbook wasn't read: %v", result)
		}
		inspection, _ := inspections[0].(map[string]any)
		observed, _ := inspection["sheet"].(map[string]any)
		if observed["sheetName"] != sheet {
			t.Fatalf("found sheet %v, want %q", observed, sheet)
		}
	}
	save("First", "REJECT", true)
	read("First")
	save("Blocked", "REJECT", false)
	read("First")
	save("Second", "REPLACE", true)
	read("Second")

	hardlink := filepath.Join(workspace, "output", "other-name.xlsx")
	symlink := filepath.Join(workspace, "output", "reparse.xlsx")
	if err := os.Link(file, hardlink); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink(file, symlink); err != nil {
		t.Fatal(err)
	}
	for _, control := range []struct{ path, authorized string }{
		{"output/other-name.xlsx", file},
		{"output/reparse.xlsx", symlink},
		{"output/native.xlsx:alternate.xlsx", file},
	} {
		source := fmt.Sprintf(`{"type":"EXISTING","path":%q}`, control.path)
		readable := fmt.Sprintf(`[{"type":"FILE","path":%q}]`, control.authorized)
		run(source, `{"type":"NONE"}`, "[]", readable, `{"type":"NONE"}`, false)
	}
	read("Second")
}
