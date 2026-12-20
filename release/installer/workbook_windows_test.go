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
	"slices"
	"strings"
	"testing"
	"unsafe"

	"golang.org/x/sys/windows"
)

func privateWorkbookParent(t *testing.T) string {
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
	t.Run("interrupted-extraction", func(t *testing.T) {
		verifyInterruptedWindowsExtraction(t, installer, archive)
	})
	t.Run("registry-path-representations", func(t *testing.T) {
		verifySealedRegistryPath(t, installer, archive)
	})
	directory := privateWorkbookParent(t)
	data, bin := filepath.Join(directory, "GridGrind data"), filepath.Join(directory, "public bin")
	restore := func() ([]byte, error) {
		return exec.Command(installer, "uninstall", "--data-dir", data).CombinedOutput()
	}
	t.Cleanup(func() {
		if output, err := restore(); err != nil {
			t.Errorf("cleaning up the workbook installer: %v\n%s", err, output)
		}
	})
	command := exec.Command(installer, "install", "--archive", archive, "--data-dir", data, "--bin-dir", bin)
	output, err := command.CombinedOutput()
	if err != nil {
		t.Fatalf("installing the workbook application: %v\n%s", err, output)
	}
	launcher := filepath.Join(bin, "gridgrind.exe")
	if !strings.Contains(string(output), "Command: "+launcher+"\n") {
		t.Fatalf("the installer reported a different command path: %s", output)
	}
	version := strings.TrimPrefix(filepath.Base(staged), "gridgrind-")
	t.Run("conventional-flags", func(t *testing.T) {
		verifyConventionalWindowsFlags(t, installer, launcher, version)
	})
	generation := version + "-" + archiveDigest(t, archive)
	workspace := t.TempDir()
	request := filepath.Join(workspace, "request.json")
	grant := filepath.Join(workspace, "grant.json")
	if err := os.WriteFile(request, []byte(`{
  "protocolVersion":2,"source":{"type":"NEW"},"persistence":{"type":"NONE"},
  "steps":[
    {"stepId":"create","target":{"type":"SHEET_BY_NAME","name":"Native"},"action":{"type":"ENSURE_SHEET"}},
    {"stepId":"summary","target":{"type":"SHEET_BY_NAME","name":"Native"},"query":{"type":"GET_SHEET_SUMMARY"}}
  ]}`), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(grant, []byte(`{
  "protocolVersion":2,"maxInputSnapshotBytes":0,"readableResources":[],"operationIds":["ENSURE_SHEET","GET_SHEET_SUMMARY"],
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
	t.Run("unicode-request-argument", func(t *testing.T) {
		observeUnicodeRequest(t, launcher, workspace, request, grant, output)
	})
	installed := filepath.Join(data, "generations", generation)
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
	output, err = restore()
	if err != nil {
		t.Fatalf("uninstalling the installed Windows workbook application: %v\n%s", err, output)
	}
	if string(output) != "GridGrind was removed.\n" {
		t.Fatalf("unexpected removal outcome: %s", output)
	}
	if _, err := os.Stat(launcher); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the public command survived uninstall: %v", err)
	}
	if output, err := restore(); err != nil || string(output) != "GridGrind is not installed.\n" {
		t.Fatalf("repeated removal returned %v: %s", err, output)
	}
	if got := workbookDigest(t, filepath.Join(workspace, "output", "native.xlsx")); got != installedProof.digest {
		t.Fatal("uninstall changed the caller's workbook")
	}
	t.Run("marked-archive-provenance", func(t *testing.T) {
		testSealedMarkedArchive(t, installer, archive, generation)
	})
}

func verifyConventionalWindowsFlags(t *testing.T, installer, launcher, version string) {
	t.Helper()
	help, err := exec.Command(installer, "--help").Output()
	if err != nil || string(help) != usage {
		t.Fatalf("installer --help: %v\n%s", err, help)
	}
	shortHelp, err := exec.Command(installer, "-h").Output()
	if err != nil || !bytes.Equal(shortHelp, help) {
		t.Fatalf("installer -h: %v\n%s", err, shortHelp)
	}
	out, err := exec.Command(installer, "--version").Output()
	if err != nil || string(out) != fmt.Sprintf("GridGrind %s installer for %s.\n", version, hostTarget()) {
		t.Fatalf("installer --version: %v\n%s", err, out)
	}
	for _, flag := range []string{"-h", "--help", "--version"} {
		command := "help"
		if flag == "--version" {
			command = "version"
		}
		expected, err := exec.Command(launcher, command, "--format", "structured").Output()
		if err != nil {
			t.Fatal(err)
		}
		actual, err := exec.Command(launcher, flag, "--format", "structured").Output()
		if err != nil || !bytes.Equal(expected, actual) {
			t.Fatalf("installed %s: %v\n%s", flag, err, actual)
		}
		t.Logf("Installed %s matches %s.", flag, command)
	}
}

func observeUnicodeRequest(t *testing.T, launcher, workspace, request, grant string, asciiResult []byte) {
	t.Helper()
	codePage := windows.GetACP()
	const filename = "測試工作簿.json"
	requestBytes, err := os.ReadFile(request)
	if err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(workspace, filename), requestBytes, 0600); err != nil {
		t.Fatal(err)
	}
	command := exec.Command(launcher, "run", "--request", filename, "--grant", filepath.Base(grant))
	command.Dir = workspace
	var diagnostics bytes.Buffer
	command.Stderr = &diagnostics
	result, err := command.Output()
	if err != nil || !bytes.Equal(result, asciiResult) {
		t.Fatalf("Unexpected CJK request result on Windows ANSI code page %d: %v\n%s\n%s", codePage, err, result, &diagnostics)
	}
	t.Logf("Windows ANSI code page %d. CJK request outcome matches the ASCII control.", codePage)
}

func qualifyResponseFiles(t *testing.T, launcher string) {
	t.Helper()
	workspace := t.TempDir()
	response := filepath.Join(workspace, "response.json")
	workbook := filepath.Join(workspace, "published.xlsx")
	const competitor = "caller-owned response"
	request := `{"protocolVersion":2,"source":{"type":"NEW"},
"persistence":{"type":"SAVE_AS","path":"published.xlsx","ifExists":"REJECT"},
"steps":[{"stepId":"create","target":{"type":"SHEET_BY_NAME","name":"Reserved"},"action":{"type":"ENSURE_SHEET"}}]}`
	grant := fmt.Sprintf(`{"protocolVersion":2,"maxInputSnapshotBytes":0,"readableResources":[],"operationIds":["ENSURE_SHEET"],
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
	stdout, stderr := invoke(2, run...)
	var refusal struct {
		ProtocolVersion int
		Command, Status string
		Problems        []struct {
			Code, Message string
			Context       struct {
				Type     string
				Argument struct{ Type, Argument string }
			}
		}
	}
	if err := json.Unmarshal(stdout, &refusal); err != nil || refusal.ProtocolVersion != 1 ||
		refusal.Command != "run" || refusal.Status != "REJECTED" || len(refusal.Problems) != 1 || len(stderr) != 0 {
		t.Fatalf("unexpected occupied-response refusal: %s, stderr: %s (%v)", stdout, stderr, err)
	}
	problem := refusal.Problems[0]
	if problem.Code != "INVALID_ARGUMENTS" || problem.Message != fmt.Sprintf("The response file already exists at %s.", response) ||
		problem.Context.Type != "PARSE_ARGUMENTS" || problem.Context.Argument.Type != "NAMED" || problem.Context.Argument.Argument != "--response" {
		t.Fatalf("occupied response did not identify --response and the blocked path: %s", stdout)
	}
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
	run := func(t *testing.T, caseName, source, persistence, steps, readable, publication string, wantSuccess bool) workbookObservation {
		t.Helper()
		request := fmt.Sprintf("{\"protocolVersion\":2,\"source\":%s,\"persistence\":%s,\"steps\":%s}", source, persistence, steps)
		grant := fmt.Sprintf(
			`{"protocolVersion":2,"maxInputSnapshotBytes":1048576,"readableResources":%s,"operationIds":["ENSURE_SHEET","GET_SHEET_SUMMARY"],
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
		if collision == "REPLACE_EXISTING" {
			authority = fmt.Sprintf(`{"type":"SAVE_AS","path":%q,"ifExists":%q,"expectedDestinationSha256":"%x"}`, file, collision, workbookDigest(t, file))
		}
		persistence := fmt.Sprintf(`{"type":"SAVE_AS","path":"output/native.xlsx","ifExists":%q}`, collision)
		result := run(t, "save "+sheet, `{"type":"NEW"}`, persistence, steps, "[]", authority, expect)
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
		result := run(t, "read "+sheet, `{"type":"EXISTING","path":"output/native.xlsx"}`, `{"type":"NONE"}`, steps, readable, `{"type":"NONE"}`, true)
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
	save("Second", "REPLACE_EXISTING", true)
	read("Second")

	refuseAlias := func(t *testing.T, path, authorized string) {
		t.Helper()
		source := fmt.Sprintf(`{"type":"EXISTING","path":%q}`, path)
		readable := fmt.Sprintf(`[{"type":"FILE","path":%q}]`, authorized)
		run(t, "refuse "+path, source, `{"type":"NONE"}`, "[]", readable, `{"type":"NONE"}`, false)
	}

	hardlink := filepath.Join(workspace, "output", "other-name.xlsx")
	if err := os.Link(file, hardlink); err != nil {
		t.Fatal(err)
	}
	refuseAlias(t, "output/other-name.xlsx", file)
	t.Run("file-symlink", func(t *testing.T) {
		symlink := filepath.Join(workspace, "output", "reparse.xlsx")
		err := os.Symlink(file, symlink)
		if errors.Is(err, windows.ERROR_PRIVILEGE_NOT_HELD) {
			t.Skip("creating Windows file symbolic links requires Developer Mode or SeCreateSymbolicLinkPrivilege")
		}
		if err != nil {
			t.Fatal(err)
		}
		refuseAlias(t, "output/reparse.xlsx", symlink)
	})
	refuseAlias(t, "output/native.xlsx:alternate.xlsx", file)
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

const archiveZoneStream = ":Zone.Identifier"

func archiveDigest(t *testing.T, name string) string {
	t.Helper()
	archive, err := os.Open(name)
	if err != nil {
		t.Fatal(err)
	}
	hash := sha256.New()
	_, err = io.Copy(hash, archive)
	if err := errors.Join(err, archive.Close()); err != nil {
		t.Fatal(err)
	}
	return fmt.Sprintf("%x", hash.Sum(nil))
}

func testSealedMarkedArchive(t *testing.T, installer, archive, generation string) {
	t.Helper()
	source := filepath.Join(t.TempDir(), "marked.zip")
	input, err := os.Open(archive)
	if err != nil {
		t.Fatal(err)
	}
	output, err := os.OpenFile(source, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		input.Close()
		t.Fatal(err)
	}
	_, copyErr := io.Copy(output, input)
	if err := errors.Join(copyErr, input.Close(), output.Close()); err != nil {
		t.Fatal(err)
	}
	mark := []byte("[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.test/portable.zip\r\n")
	if err := os.WriteFile(source+archiveZoneStream, mark, 0o600); err != nil {
		t.Fatal(err)
	}
	directory := privateWorkbookParent(t)
	installData := filepath.Join(directory, "marked")
	remove := func() ([]byte, error) {
		return exec.Command(installer, "uninstall", "--data-dir", installData).CombinedOutput()
	}
	t.Cleanup(func() {
		if output, err := remove(); err != nil {
			t.Errorf("cleaning up the marked workbook installer: %v\n%s", err, output)
		}
	})
	data, err := exec.Command(installer, "install", "--archive", source, "--data-dir", installData).CombinedOutput()
	if err != nil {
		t.Fatalf("the sealed installer refused the marked ZIP: %v\n%s", err, data)
	}
	launcher := filepath.Join(installData, "bin", "gridgrind.exe")
	java := filepath.Join(installData, "generations", generation, "runtime", "bin", "java.exe")
	script := filepath.Join(installData, "generations", generation, "bin", "gridgrind.cmd")
	for _, path := range []string{source, launcher, java, script} {
		got, err := os.ReadFile(path + archiveZoneStream)
		if err != nil || !bytes.Equal(got, mark) {
			t.Fatalf("the mark was not preserved on %q: %v", path, err)
		}
	}
	data, err = remove()
	if err != nil {
		t.Fatalf("the sealed installer could not remove the marked installation: %v\n%s", err, data)
	}
	if _, err := os.Lstat(launcher); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the marked launcher survived uninstall: %v", err)
	}
}
