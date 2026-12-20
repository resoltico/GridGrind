package main

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"testing"
)

func qualifyNativeRecipe(t *testing.T, launcher, direct string) {
	t.Helper()
	workspace := t.TempDir()
	distribution, err := zip.OpenReader(filepath.Join(direct, "lib", "gridgrind.jar"))
	if err != nil {
		t.Fatal(err)
	}
	defer distribution.Close()
	const directory = "recipe µ sheetwork"
	args := []string{"recipe", "materialize", "CUSTOM_XML", "--workspace", directory}
	stdout, _ := runNativeCli(t, launcher, workspace, 0, args...)
	root := filepath.Join(workspace, directory)
	before, err := os.Stat(root)
	if err != nil {
		t.Fatal(err)
	}
	request := filepath.Join(root, "custom-xml-request.json")
	written, err := os.ReadFile(request)
	if err != nil || !json.Valid(written) || !bytes.Equal(bytes.TrimSpace(stdout), bytes.TrimSpace(written)) {
		t.Fatalf("recipe request publication differed from stdout: %s (%v)", written, err)
	}
	directArgs := append([]string{"-jar", filepath.Join(direct, "lib", "gridgrind.jar")}, args...)
	directStdout, _ := runNativeCli(t, filepath.Join(direct, "runtime", "bin", "java.exe"), t.TempDir(), 0, directArgs...)
	if !bytes.Equal(stdout, directStdout) {
		t.Fatal("installed and direct recipe output differed")
	}
	const base = "custom-xml-assets/"
	for _, name := range []string{base + "custom-xml-mapping.xlsx", base + "custom-xml-update.xml"} {
		file, err := distribution.Open("gridgrind/recipe-assets/" + name)
		if err != nil {
			t.Fatal(err)
		}
		want, err := io.ReadAll(file)
		file.Close()
		if err != nil {
			t.Fatal(err)
		}
		got, err := os.ReadFile(filepath.Join(root, filepath.FromSlash(name)))
		if err != nil || !bytes.Equal(got, want) {
			t.Fatalf("published recipe asset %s differed from the retained JAR: %v", name, err)
		}
	}
	const sentinel = "caller sentinel"
	writeNativeFixture(t, filepath.Join(root, "preserve.txt"), []byte(sentinel))
	refused, _ := runNativeCli(t, launcher, workspace, 2, args...)
	var failure struct{ Problems []struct{ Message string } }
	if err := json.Unmarshal(refused, &failure); err != nil || len(failure.Problems) != 1 ||
		failure.Problems[0].Message != "Workspace already exists: "+root {
		t.Fatalf("the occupied recipe did not report the collision: %s (%v)", refused, err)
	}
	after, err := os.Stat(root)
	if err != nil || !os.SameFile(before, after) {
		t.Fatalf("the occupied recipe directory changed identity: %v", err)
	}
	kept, err := os.ReadFile(filepath.Join(root, "preserve.txt"))
	if err != nil || string(kept) != sentinel {
		t.Fatalf("the occupied recipe changed a caller file: %q (%v)", kept, err)
	}
	outside := t.TempDir()
	if err := createTestJunction(outside, filepath.Join(workspace, "reparse-parent")); err != nil {
		t.Fatal(err)
	}
	refused, _ = runNativeCli(t, launcher, workspace, 2,
		"recipe", "materialize", "CUSTOM_XML", "--workspace", "reparse-parent/forbidden")
	if err := json.Unmarshal(refused, &failure); err != nil || len(failure.Problems) != 1 ||
		!strings.Contains(failure.Problems[0].Message, "reparse points are not accepted") {
		t.Fatalf("recipe did not report the reparse-point refusal: %s (%v)", refused, err)
	}
	if entries, err := os.ReadDir(outside); err != nil || len(entries) != 0 {
		t.Fatalf("recipe changed the directory behind the reparse point: %v (%v)", entries, err)
	}
	entries, err := os.ReadDir(workspace)
	if err != nil {
		t.Fatal(err)
	}
	for _, entry := range entries {
		if strings.HasPrefix(entry.Name(), ".gridgrind-recipe-stage-") {
			t.Fatalf("recipe left private stage %s after the known collision", entry.Name())
		}
	}
}

func qualifyNativeCli(t *testing.T, launcher, workspace string) {
	t.Helper()
	for _, control := range []struct {
		name string
		run  func(*testing.T, string, string)
	}{
		{"native-response-file", qualifyNativeResponse},
		{"native-file-secret", qualifyFileSecret},
	} {
		t.Run(control.name, func(t *testing.T) {
			dir, err := os.MkdirTemp(workspace, control.name+"-")
			if err != nil {
				t.Fatal(err)
			}
			t.Cleanup(func() {
				if err := os.RemoveAll(dir); err != nil {
					t.Error(err)
				}
			})
			control.run(t, launcher, dir)
		})
	}
}

func qualifyNativeResponse(t *testing.T, launcher, dir string) {
	t.Helper()
	baseline, _ := runNativeCli(t, launcher, dir, 0, "version", "--format", "structured")
	if !json.Valid(baseline) {
		t.Fatalf("version returned invalid JSON: %s", baseline)
	}
	responses := filepath.Join(dir, "responses")
	refused, _ := runNativeCli(t, launcher, dir, 2, "version", "--format", "structured", "--response", "responses/version.json")
	var failure struct{ Problems []struct{ Code string } }
	if err := json.Unmarshal(refused, &failure); err != nil || len(failure.Problems) != 1 ||
		failure.Problems[0].Code != "INVALID_ARGUMENTS" {
		t.Fatalf("missing response directory did not produce an argument refusal: %s (%v)", refused, err)
	}
	if _, err := os.Lstat(responses); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("GridGrind must leave the missing response directory absent: %v", err)
	}
	if err := os.Mkdir(responses, 0o700); err != nil {
		t.Fatal(err)
	}
	stdout, _ := runNativeCli(t, launcher, dir, 0, "version", "--format", "structured", "--response", "responses/version.json")
	if len(stdout) != 0 {
		t.Fatalf("version with a fresh response emitted primary stdout: %s", stdout)
	}
	saved, err := os.ReadFile(filepath.Join(responses, "version.json"))
	if err != nil || !bytes.Equal(saved, baseline) {
		t.Fatalf("published response differs from the direct payload: %s (%v)", saved, err)
	}

	occupied := filepath.Join(responses, "occupied.json")
	const competitor = "caller-owned response"
	writeNativeFixture(t, occupied, []byte(competitor))
	before, err := os.Stat(occupied)
	if err != nil {
		t.Fatal(err)
	}
	stdout, stderr := runNativeCli(t, launcher, dir, 1, "version", "--format", "structured", "--response", "responses/occupied.json")
	if !bytes.Equal(stdout, baseline) {
		t.Fatalf("occupied response did not preserve the direct payload: %s", stdout)
	}
	var notice struct{ Reason, WroteTo, ResponsePath string }
	if err := json.Unmarshal(stderr, &notice); err != nil || notice.Reason != "RESPONSE_WRITE_FAILED" ||
		notice.WroteTo != "STDOUT" || notice.ResponsePath != occupied {
		t.Fatalf("unexpected occupied response transport notice: %s (%v)", stderr, err)
	}
	after, err := os.Stat(occupied)
	if err != nil || !os.SameFile(before, after) {
		t.Fatalf("occupied response changed file identity: %v", err)
	}
	data, err := os.ReadFile(occupied)
	if err != nil || string(data) != competitor {
		t.Fatalf("occupied response changed: %q (%v)", data, err)
	}
}

func qualifyFileSecret(t *testing.T, launcher, dir string) {
	t.Helper()
	provider := filepath.Join(dir, "fixture-secrets")
	if err := os.Mkdir(provider, 0o700); err != nil {
		t.Fatal(err)
	}
	secret := filepath.Join(provider, "workbook-password")
	writeNativeFixture(t, secret, []byte("GridGrind synthetic qualification only"))

	writeEncrypted := func(name string, exit int) []byte {
		t.Helper()
		plan := fmt.Sprintf(`{"protocolVersion":2,"source":{"type":"NEW"},
"persistence":{"type":"SAVE_AS","path":%q,"ifExists":"REJECT",
"security":{"encryption":{"type":"ENCRYPT","encryption":{"passwordRef":{"id":"workbook-password"}}},"signature":{"type":"NONE"}}},
"steps":[{"stepId":"sheet","target":{"type":"SHEET_BY_NAME","name":"Encrypted"},"action":{"type":"ENSURE_SHEET"}}]}`, name)
		grant := fmt.Sprintf(`{"protocolVersion":2,"maxInputSnapshotBytes":0,"readableResources":[],"operationIds":["ENSURE_SHEET"],
"targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":{"type":"SAVE_AS","path":%q,"ifExists":"REJECT"},
"allowedSecretReferences":[{"id":"workbook-password"}],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}`, filepath.Join(dir, name))
		writeNativeFixture(t, filepath.Join(dir, "encrypt.json"), []byte(plan))
		writeNativeFixture(t, filepath.Join(dir, "encrypt-grant.json"), []byte(grant))
		stdout, _ := runNativeCli(t, launcher, dir, exit, "run", "--request", "encrypt.json", "--grant", "encrypt-grant.json",
			"--secrets-provider", "fixture-secrets")
		return stdout
	}
	published := writeEncrypted("encrypted.xlsx", 0)
	var result struct {
		Status      string
		Persistence struct{ Publication struct{ Status string } }
	}
	if err := json.Unmarshal(published, &result); err != nil || result.Status != "SUCCEEDED" || result.Persistence.Publication.Status != "PUBLISHED" {
		t.Fatalf("encrypted workbook was not published: %s (%v)", published, err)
	}
	workbook := filepath.Join(dir, "encrypted.xlsx")
	file, err := os.Open(workbook)
	if err != nil {
		t.Fatal(err)
	}
	var signature [8]byte
	_, err = io.ReadFull(file, signature[:])
	file.Close()
	if err != nil || signature != [8]byte{0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1} {
		t.Fatalf("saved workbook did not have an encrypted compound-file envelope: %x (%v)", signature, err)
	}

	const readPlan = `{"protocolVersion":2,"source":{"type":"EXISTING","path":"encrypted.xlsx","security":{"passwordRef":{"id":"workbook-password"}}},
"persistence":{"type":"NONE"},"steps":[{"stepId":"security","target":{"type":"WORKBOOK_CURRENT"},"query":{"type":"GET_PACKAGE_SECURITY"}}]}`
	readGrant := fmt.Sprintf(`{"protocolVersion":2,"maxInputSnapshotBytes":1048576,"readableResources":[{"type":"FILE","path":%q}],"operationIds":["GET_PACKAGE_SECURITY"],
"targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":{"type":"NONE"},
"allowedSecretReferences":[{"id":"workbook-password"}],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}`, workbook)
	writeNativeFixture(t, filepath.Join(dir, "decrypt.json"), []byte(readPlan))
	writeNativeFixture(t, filepath.Join(dir, "decrypt-grant.json"), []byte(readGrant))
	decrypted, _ := runNativeCli(t, launcher, dir, 0, "run", "--request", "decrypt.json", "--grant", "decrypt-grant.json",
		"--secrets-provider", "fixture-secrets")
	var inspection struct {
		Status      string
		Inspections []struct {
			Security struct{ Encryption struct{ Type string } }
		}
	}
	if err := json.Unmarshal(decrypted, &inspection); err != nil || inspection.Status != "SUCCEEDED" ||
		len(inspection.Inspections) != 1 || inspection.Inspections[0].Security.Encryption.Type != "ENCRYPTED" {
		t.Fatalf("authorized file secret did not reopen encrypted workbook: %s (%v)", decrypted, err)
	}

	writeNativeFixture(t, secret, bytes.Repeat([]byte{'x'}, 65_537))
	refused := writeEncrypted("oversized-secret.xlsx", 1)
	var failure struct {
		Status  string
		Problem struct{ Code string }
	}
	if err := json.Unmarshal(refused, &failure); err != nil || failure.Status != "FAILED" || failure.Problem.Code != "INVALID_REQUEST" ||
		!bytes.Contains(refused, []byte("65536 bytes")) {
		t.Fatalf("oversized file secret did not report the byte limit: %s (%v)", refused, err)
	}
	if _, err := os.Lstat(filepath.Join(dir, "oversized-secret.xlsx")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("oversized file secret did not prevent publication: %v", err)
	}
}

func writeNativeFixture(t *testing.T, path string, data []byte) {
	t.Helper()
	if err := os.WriteFile(path, data, 0o600); err != nil {
		t.Fatal(err)
	}
}

func runNativeCli(t *testing.T, launcher, dir string, wantExit int, arguments ...string) ([]byte, []byte) {
	t.Helper()
	command := exec.Command(launcher, arguments...)
	command.Dir = dir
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
