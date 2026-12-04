package main

import (
	"bytes"
	"crypto/sha256"
	"encoding/json"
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

func TestSealedInstallerPublishesOnceOnNativeNTFS(t *testing.T) {
	directory := privateTestParent(t)
	facts := map[string]struct {
		target  string
		machine uint16
	}{"amd64": {"windows-x64", 0x8664}, "arm64": {"windows-arm64", 0xaa64}}[runtime.GOARCH]
	members := packageMembers(facts.machine)
	self, err := os.Executable()
	if err != nil {
		t.Fatal(err)
	}
	members[2].data, err = os.ReadFile(self)
	if err != nil {
		t.Fatal(err)
	}
	archive := zipBytes(t, members)
	archivePath := filepath.Join(t.TempDir(), "trial.zip")
	if err := os.WriteFile(archivePath, archive, 0o600); err != nil {
		t.Fatal(err)
	}
	pins := identity{facts.target, "1.0.0", int64(len(archive)), fmt.Sprintf("%x", sha256.Sum256(archive)), fmt.Sprintf("%x", sha256.Sum256(jar))}
	encoded, err := json.Marshal(pins)
	if err != nil {
		t.Fatal(err)
	}
	oldPins := packagePins
	defer func() { packagePins = oldPins }()
	packagePins = string(encoded)
	args := []string{"install", "-archive", archivePath, "-install-dir", directory}
	var output bytes.Buffer
	if err := run(args, &output); err != nil {
		t.Fatal(err)
	}
	launcher := filepath.Join(directory, root, "bin", "gridgrind.exe")
	if strings.TrimSpace(output.String()) != launcher {
		t.Fatalf("reported launcher %q, want %q", output.String(), launcher)
	}
	if output, err := exec.Command(launcher, "-test.run=^$").CombinedOutput(); err != nil {
		t.Fatalf("starting installed executable: %v\n%s", err, output)
	}
	if err := run(args, io.Discard); err == nil || !strings.Contains(err.Error(), "installation already exists") {
		t.Fatalf("duplicate install returned %v", err)
	}
	remaining, err := os.ReadDir(directory)
	if err != nil || len(remaining) != 1 || remaining[0].Name() != root {
		t.Fatalf("unexpected entries after a refused install: %v, %v", remaining, err)
	}
	installedJar, err := os.ReadFile(filepath.Join(directory, root, "lib", "gridgrind.jar"))
	if err != nil || !bytes.Equal(installedJar, jar) {
		t.Fatalf("installed JAR differs: %v", err)
	}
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
