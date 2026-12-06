package main

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"maps"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"slices"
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
	staged := os.Getenv("GRIDGRIND_QUALIFIED_PACKAGE")
	if installer == "" && archive == "" && staged == "" {
		t.Skip("requires the pinned candidate JVM and retained JAR from release_tooling.qualify_windows_workbooks")
	}
	if installer == "" || archive == "" || staged == "" {
		t.Fatal("qualification requires the sealed installer, ZIP and direct package")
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
	installed := filepath.Join(directory, installlayout.State, installlayout.Generations, filepath.Base(staged))
	installedProof := qualifyFiles(t, workspace, installed, launcher)
	directWorkspace := t.TempDir()
	directProof := qualifyFiles(t, directWorkspace, staged, filepath.Join(staged, "runtime", "bin", "java.exe"),
		"-jar", filepath.Join(staged, "lib", "gridgrind.jar"))
	if !slices.Equal(installedProof.observations, directProof.observations) {
		t.Fatalf("installed and direct workbook outcomes differ:\ninstalled: %+v\ndirect: %+v",
			installedProof.observations, directProof.observations)
	}
	if !maps.Equal(installedProof.parts, directProof.parts) {
		t.Fatalf("installed and direct workbook parts differ:\ninstalled: %x\ndirect: %x", installedProof.parts, directProof.parts)
	}
	t.Logf("Installed and direct Java agreed on %d workbook outcomes and %d saved XML parts.",
		len(installedProof.observations), len(installedProof.parts))
	t.Run("response-file-transport", func(t *testing.T) {
		qualifyResponseFiles(t, launcher)
	})
	t.Run("native-cli-files", func(t *testing.T) {
		qualifyNativeCli(t, launcher, t.TempDir())
	})
	t.Run("native-recipe-publication", func(t *testing.T) {
		qualifyNativeRecipe(t, launcher, staged)
	})
	t.Run("forced-launcher-termination", func(t *testing.T) {
		verifyLauncherOwnsJVM(t, launcher, installed)
	})
	output, err = exec.Command(installer, "uninstall", "-install-dir", directory).CombinedOutput()
	if err != nil {
		t.Fatalf("uninstalling the installed Windows workbook application: %v\n%s", err, output)
	}
	if _, err := os.Stat(launcher); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the public command survived uninstall: %v", err)
	}
	if got := workbookDigest(t, filepath.Join(workspace, "output", "native.xlsx")); got != installedProof.digest {
		t.Fatal("uninstall changed the caller's workbook")
	}
	if os.Getenv("GRIDGRIND_QUALIFIED_MARKED") == "yes" {
		t.Run("marked-archive-provenance", func(t *testing.T) {
			testSealedMarkedArchive(t, installer, archive, filepath.Base(staged))
		})
	}
}

func qualifyResponseFiles(t *testing.T, launcher string) {
	t.Helper()
	workspace := t.TempDir()
	response := filepath.Join(workspace, "response.json")
	workbook := filepath.Join(workspace, "published.xlsx")
	const competitor = "caller-owned response"
	request := `{"protocolVersion":1,"source":{"type":"NEW"},
"persistence":{"type":"SAVE_AS","path":"published.xlsx","ifExists":"REJECT"},
"steps":[{"stepId":"create","target":{"type":"SHEET_BY_NAME","name":"Reserved"},"action":{"type":"ENSURE_SHEET"}}]}`
	grant := fmt.Sprintf(`{"maxInputSnapshotBytes":0,"readableResources":[],"operationIds":["ENSURE_SHEET"],
"targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":{"type":"SAVE_AS","path":%q,"ifExists":"REJECT"},
"allowedSecretReferences":[],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}`, workbook)
	for name, data := range map[string]string{"request.json": request, "grant.json": grant, "response.json": competitor} {
		if err := os.WriteFile(filepath.Join(workspace, name), []byte(data), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	invoke := func(wantExit int, arguments ...string) ([]byte, []byte) {
		t.Helper()
		command := exec.Command(launcher, arguments...)
		command.Dir = workspace
		var stderr bytes.Buffer
		command.Stderr = &stderr
		stdout, err := command.Output()
		exit := 0
		if err != nil {
			var status *exec.ExitError
			if !errors.As(err, &status) {
				t.Fatal(err)
			}
			exit = status.ExitCode()
		}
		if exit != wantExit {
			t.Fatalf("%v exited %d, want %d\n%s\n%s", arguments, exit, wantExit, stdout, stderr.Bytes())
		}
		return stdout, stderr.Bytes()
	}
	assertNotice := func(stderr []byte, reason, destination string) {
		t.Helper()
		var notice struct{ Reason, WroteTo, ResponsePath string }
		if err := json.Unmarshal(stderr, &notice); err != nil || notice.Reason != reason ||
			notice.WroteTo != destination || notice.ResponsePath != response {
			t.Fatalf("unexpected response transport notice: %s (%v)", stderr, err)
		}
	}
	assertCompetitor := func() {
		t.Helper()
		if data, err := os.ReadFile(response); err != nil || string(data) != competitor {
			t.Fatalf("caller response changed: %q, %v", data, err)
		}
	}
	run := []string{"run", "--request", "request.json", "--grant", "grant.json", "--response", "response.json"}
	stdout, stderr := invoke(1, run...)
	if len(stdout) != 0 {
		t.Fatalf("occupied response produced a primary payload: %s", stdout)
	}
	assertNotice(stderr, "RESPONSE_PATH_EXISTS", "NOT_DELIVERED")
	assertCompetitor()
	if _, err := os.Lstat(workbook); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("response occupation did not prevent workbook publication: %v", err)
	}

	version := []string{"version", "--format", "structured"}
	baseline, _ := invoke(0, version...)
	stdout, stderr = invoke(1, append(version, "--response", "response.json")...)
	if !json.Valid(baseline) || !bytes.Equal(stdout, baseline) {
		t.Fatalf("stdout fallback differed from the structured version: %s, want %s", stdout, baseline)
	}
	assertNotice(stderr, "RESPONSE_WRITE_FAILED", "STDOUT")
	assertCompetitor()

	if err := os.Remove(response); err != nil {
		t.Fatal(err)
	}
	stdout, _ = invoke(0, run...)
	if len(stdout) != 0 {
		t.Fatalf("reserved response also emitted primary stdout: %s", stdout)
	}
	data, err := os.ReadFile(response)
	if err != nil {
		t.Fatal(err)
	}
	var result struct {
		Status      string
		Persistence struct{ Publication struct{ Status string } }
	}
	if err := json.Unmarshal(data, &result); err != nil || result.Status != "SUCCEEDED" || result.Persistence.Publication.Status != "PUBLISHED" {
		t.Fatalf("reserved response does not report successful publication: %s (%v)", data, err)
	}
	workbookParts(t, workbook)
}

type workbookObservation struct {
	caseName, status, problem, publication, durability, sheet string
	exitCode                                                  int
}

type workbookProof struct {
	observations []workbookObservation
	parts        map[string][32]byte
	digest       [32]byte
}

func qualifyFiles(t *testing.T, workspace, home, executable string, prefix ...string) workbookProof {
	t.Helper()
	file := filepath.Join(workspace, "output", "native.xlsx")
	var proof workbookProof
	run := func(caseName, source, persistence, steps, readable, publication string, wantSuccess bool) workbookObservation {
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
		arguments := append(slices.Clone(prefix), "run", "--request", "request.json", "--grant", "grant.json")
		command := exec.Command(executable, arguments...)
		command.Dir = workspace
		for _, setting := range command.Environ() {
			name, _, _ := strings.Cut(setting, "=")
			switch strings.ToUpper(name) {
			case "JDK_JAVA_OPTIONS", "JAVA_TOOL_OPTIONS", "_JAVA_OPTIONS":
			default:
				command.Env = append(command.Env, setting)
			}
		}
		command.Env = append(command.Env, "JDK_JAVA_OPTIONS=--illegal-native-access=deny --illegal-final-field-mutation=deny -XshowSettings:properties")
		var diagnostics bytes.Buffer
		command.Stderr = &diagnostics
		output, err := command.Output()
		observation := workbookObservation{caseName: caseName}
		if (err == nil) != wantSuccess {
			t.Fatalf("%s via %q: %v\n%s\n%s", caseName, executable, err, output, &diagnostics)
		}
		if err != nil {
			var failed *exec.ExitError
			if !errors.As(err, &failed) {
				t.Fatalf("%s failed to start: %v", caseName, err)
			}
			observation.exitCode = failed.ExitCode()
		}
		verifyWorkbookVM(t, home, diagnostics.String())
		var result struct {
			Status      string
			Problem     struct{ Code string }
			Persistence struct {
				Publication struct {
					Status     string
					Durability struct{ Type string }
				}
			}
			Inspections []struct {
				Sheet struct{ SheetName string }
			}
		}
		if err := json.Unmarshal(output, &result); err != nil {
			t.Fatalf("invalid workbook result for %s: %v\n%s", caseName, err, output)
		}
		observation.status = result.Status
		observation.problem = result.Problem.Code
		observation.publication = result.Persistence.Publication.Status
		observation.durability = result.Persistence.Publication.Durability.Type
		if len(result.Inspections) == 1 {
			observation.sheet = result.Inspections[0].Sheet.SheetName
		}
		if wantSuccess && observation.status != "SUCCEEDED" || !wantSuccess && observation.problem == "" {
			t.Fatalf("unexpected result for %s: %s", caseName, output)
		}
		proof.observations = append(proof.observations, observation)
		return observation
	}
	save := func(sheet, collision string, expect bool) {
		steps := fmt.Sprintf(`[{"stepId":"create","target":{"type":"SHEET_BY_NAME","name":%q},"action":{"type":"ENSURE_SHEET"}}]`, sheet)
		authority := fmt.Sprintf(`{"type":"SAVE_AS","path":%q,"ifExists":%q}`, file, collision)
		persistence := fmt.Sprintf(`{"type":"SAVE_AS","path":"output/native.xlsx","ifExists":%q}`, collision)
		result := run("save "+sheet, `{"type":"NEW"}`, persistence, steps, "[]", authority, expect)
		if expect && (result.publication != "PUBLISHED" || result.durability != "FILE_SYNCED_DIRECTORY_UNESTABLISHED") {
			t.Fatalf("workbook wasn't published: %+v", result)
		}
		if !expect && result.problem != "OUTPUT_PATH_ALREADY_EXISTS" {
			t.Fatalf("occupied publication failed for the wrong reason: %+v", result)
		}
	}
	read := func(sheet string) {
		steps := fmt.Sprintf(`[{"stepId":"inspect","target":{"type":"SHEET_BY_NAME","name":%q},"query":{"type":"GET_SHEET_SUMMARY"}}]`, sheet)
		readable := fmt.Sprintf(`[{"type":"FILE","path":%q}]`, file)
		result := run("read "+sheet, `{"type":"EXISTING","path":"output/native.xlsx"}`, `{"type":"NONE"}`, steps, readable, `{"type":"NONE"}`, true)
		if result.sheet != sheet {
			t.Fatalf("found sheet %q, want %q", result.sheet, sheet)
		}
	}
	save("First", "REJECT", true)
	read("First")
	before := workbookDigest(t, file)
	save("Blocked", "REJECT", false)
	if got := workbookDigest(t, file); got != before {
		t.Fatal("occupied publication changed the original workbook bytes")
	}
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
		run("refuse "+control.path, source, `{"type":"NONE"}`, "[]", readable, `{"type":"NONE"}`, false)
	}
	read("Second")
	proof.parts = workbookParts(t, file)
	proof.digest = workbookDigest(t, file)
	return proof
}

func verifyWorkbookVM(t *testing.T, home, diagnostics string) {
	t.Helper()
	properties := map[string]string{
		"java.home":       filepath.Join(home, "runtime"),
		"java.class.path": filepath.Join(home, "lib", "gridgrind.jar"),
	}
	for _, line := range strings.Split(diagnostics, "\n") {
		key, value, _ := strings.Cut(strings.TrimSpace(line), " = ")
		if expected, ok := properties[key]; ok && strings.EqualFold(filepath.Clean(value), expected) {
			delete(properties, key)
		}
	}
	if len(properties) != 0 {
		t.Fatalf("Java process did not report the expected runtime or JAR: %v\n%s", properties, diagnostics)
	}
}

func workbookDigest(t *testing.T, filename string) [32]byte {
	t.Helper()
	data, err := os.ReadFile(filename)
	if err != nil {
		t.Fatal(err)
	}
	return sha256.Sum256(data)
}

func workbookParts(t *testing.T, filename string) map[string][32]byte {
	t.Helper()
	workbook, err := zip.OpenReader(filename)
	if err != nil {
		t.Fatal(err)
	}
	defer workbook.Close()
	parts := map[string][32]byte{}
	for _, name := range []string{"xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet1.xml"} {
		entry, err := workbook.Open(name)
		if err != nil {
			t.Fatal(err)
		}
		data, err := io.ReadAll(io.LimitReader(entry, 1<<20+1))
		entry.Close()
		if err != nil || len(data) == 0 || len(data) > 1<<20 {
			t.Fatalf("invalid workbook part %q: %d bytes, %v", name, len(data), err)
		}
		parts[name] = sha256.Sum256(data)
	}
	return parts
}
