package main

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"reflect"
	"runtime"
	"sort"
	"strings"

	"gridgrind/installer/internal/installlayout"
)

const (
	stateSchema = 4
	stateFormat = "gridgrind-installation"
	stateName   = "installation.json"
	scratchName = ".installation-work"
)

type locations struct {
	data string
	bin  string
}

type object struct {
	Path string `json:"path"`
	ID   string `json:"id"`
}

type generation struct {
	Pins    identity `json:"pins"`
	Entries []object `json:"entries"`
}

type publication struct {
	Temporary string `json:"temporary"`
	Command   object `json:"command"`
}

type registryPath struct {
	Exists       bool   `json:"exists"`
	Kind         uint32 `json:"kind"`
	Value        string `json:"value"`
	TrailingNULs int    `json:"trailingNuls"`
}

type pathChange struct {
	Before registryPath `json:"before"`
	After  registryPath `json:"after"`
}

type state struct {
	Format            string                `json:"format"`
	Schema            int                   `json:"schema"`
	DataID            string                `json:"dataId"`
	ScratchID         string                `json:"scratchId"`
	TransactionWorkID string                `json:"transactionWorkId"`
	BootstrapTemp     string                `json:"bootstrapTemp"`
	BootstrapInBin    bool                  `json:"bootstrapInBin,omitempty"`
	GenerationsID     string                `json:"generationsId"`
	GenerationsTemp   string                `json:"generationsTemp"`
	ActiveID          string                `json:"activeId"`
	Bin               string                `json:"bin"`
	Active            string                `json:"active"`
	Previous          string                `json:"previous"`
	Activating        string                `json:"activating"`
	Switch            publication           `json:"switch"`
	Stage             object                `json:"stage"`
	StageTarget       string                `json:"stageTarget"`
	Installed         map[string]generation `json:"installed"`
	Public            []publication         `json:"public"`
	Path              *pathChange           `json:"path"`
	PathApplied       bool                  `json:"pathApplied"`
	Removing          bool                  `json:"removing"`
	DataCreated       bool                  `json:"dataCreated"`
	PrivateBinID      string                `json:"privateBinId"`
}

func (l locations) privateBin() bool {
	return runtime.GOOS == "windows" && l.bin == filepath.Join(l.data, "bin")
}

func linkedDirectoryError(path string) error {
	if physical, err := filepath.EvalSymlinks(path); err == nil {
		if physical != path {
			return fmt.Errorf("installation path component %q is a link to %q. Use the physical path %q for that component", path, physical, physical)
		}
		// Go may preserve a Windows junction's name when resolving it. Read the recorded
		// target for the refusal message while leaving all directory access checks unchanged.
		if runtime.GOOS == "windows" {
			if target, err := os.Readlink(path); err == nil && filepath.IsAbs(target) && target != path {
				return fmt.Errorf("installation path component %q is a link to %q. Use a physical path without links", path, target)
			}
		}
	}
	return fmt.Errorf("installation path component %q is a link. Use a physical path without links", path)
}

func (l locations) command() string {
	name := installlayout.POSIXLauncher
	if runtime.GOOS == "windows" {
		name = installlayout.Launcher
	}
	return filepath.Join(l.bin, name)
}

func (l locations) refuseOldState() error {
	paths := []string{l.bin, l.data}
	if home, err := os.UserHomeDir(); err == nil && runtime.GOOS != "windows" {
		paths = append(paths, filepath.Join(home, ".local", "bin"))
	} else if runtime.GOOS == "windows" {
		if base := os.Getenv("LOCALAPPDATA"); filepath.IsAbs(base) {
			paths = append(paths, filepath.Join(base, "GridGrind"), filepath.Join(base, "Programs", "GridGrind"))
		}
	}
	for _, directory := range paths {
		for _, name := range []string{".gridgrind-install.lock", ".gridgrind-install", ".gridgrind-install-removal", ".gridgrind-removal.json"} {
			path := filepath.Join(directory, name)
			if _, err := os.Lstat(path); errors.Is(err, os.ErrNotExist) {
				continue
			} else if err != nil {
				return err
			}
			remedy := "Run the uninstall command from the installer that created it first."
			if runtime.GOOS == "darwin" {
				remedy = "Run install-gridgrind-macos-arm64.sh --uninstall from GridGrind v0.79.0 first. For a custom location also pass its --install-dir."
				if name == ".gridgrind-install.lock" {
					remedy = "If the v0.79.0 installer was interrupted, confirm it is no longer running and remove the empty lock directory with rmdir. " + remedy
				}
			}
			return fmt.Errorf("unsupported GridGrind installation state at %q. %s", path, remedy)
		}
	}
	return nil
}

func contained(parent, name string) bool {
	relative, err := filepath.Rel(parent, name)
	return err == nil && filepath.IsLocal(relative)
}

func (l locations) validate() error {
	if !filepath.IsAbs(l.data) || !filepath.IsAbs(l.bin) || contained(l.bin, l.data) ||
		(contained(l.data, l.bin) && (runtime.GOOS != "windows" || l.bin != filepath.Join(l.data, "bin"))) {
		return fmt.Errorf("installation data and command directories overlap or are invalid")
	}
	for _, directory := range []string{l.data, l.bin} {
		for parent := filepath.Dir(directory); parent != directory; parent = filepath.Dir(directory) {
			if _, err := os.Lstat(filepath.Join(parent, stateName)); err == nil && (directory != l.bin || parent != l.data) {
				return fmt.Errorf("installation path is inside an existing GridGrind installation: %q", directory)
			}
			directory = parent
		}
	}
	if strings.ContainsAny(l.data+l.bin, "\r\n") {
		return fmt.Errorf("installation paths must occupy a single line")
	}
	return nil
}

// The header is diagnostic only. Paths from an unsupported or damaged
// record are never used to open, modify or remove files.
type stateHeader struct {
	Schema int    `json:"schema"`
	Bin    string `json:"bin"`
}

func (l locations) refuseState(header stateHeader, problem error) error {
	command := fmt.Sprintf("Inspect the requested command path %q.", l.command())
	if filepath.IsAbs(header.Bin) {
		command = fmt.Sprintf("Inspect the command path recorded as %q.", (locations{bin: header.Bin}).command())
	}
	if header.Schema > 0 && header.Schema < stateSchema {
		return operationRefusal(fmt.Sprintf("The GridGrind installation at %q uses older state schema %d. %s Run uninstall with the installer that created it, then retry.", l.data, header.Schema, command))
	}
	if problem == errCandidateState {
		return operationRefusal(fmt.Sprintf("The GridGrind installation at %q uses an earlier unpublished state format. %s Run uninstall with the installer that created it, then retry.", l.data, command))
	}
	if header.Schema > stateSchema {
		return operationRefusal(fmt.Sprintf("The GridGrind installation at %q uses newer state schema %d. %s Use the newer installer that created this state.", l.data, header.Schema, command))
	}
	return operationRefusal(fmt.Sprintf("The GridGrind installation state at %q is damaged or unreadable. %s Inspect the data directory and command link. Remove only entries you have verified belong to this installation, by hand, before retrying. Record error: %v.", l.data, command, problem))
}

func (l locations) read() (*state, error) {
	file, err := openArchiveSource(filepath.Join(l.data, stateName))
	if errors.Is(err, os.ErrNotExist) {
		return nil, err
	}
	if err != nil {
		return nil, l.refuseState(stateHeader{}, err)
	}
	defer file.Close()
	input := json.NewDecoder(file)
	var record json.RawMessage
	if err := input.Decode(&record); err != nil {
		return nil, l.refuseState(stateHeader{}, err)
	}
	var rawHeader struct {
		Schema json.RawMessage `json:"schema"`
		Bin    json.RawMessage `json:"bin"`
	}
	if err := json.Unmarshal(record, &rawHeader); err != nil {
		return nil, l.refuseState(stateHeader{}, err)
	}
	var header stateHeader
	_ = json.Unmarshal(rawHeader.Schema, &header.Schema)
	_ = json.Unmarshal(rawHeader.Bin, &header.Bin)
	if _, err := input.Token(); err != io.EOF {
		header.Schema = 0
		return nil, l.refuseState(header, errors.New("unexpected bytes after the GridGrind installation record"))
	}
	if header.Schema > 0 && header.Schema != stateSchema {
		return nil, l.refuseState(header, nil)
	}
	decoder := json.NewDecoder(bytes.NewReader(record))
	decoder.DisallowUnknownFields()
	var s state
	if err := decoder.Decode(&s); err != nil {
		return nil, l.refuseState(header, err)
	}
	if s.Schema != stateSchema || s.DataID == "" || s.ScratchID == "" || s.TransactionWorkID == "" || s.Installed == nil || !filepath.IsAbs(s.Bin) {
		return nil, l.refuseState(header, errors.New("missing or invalid required installation fields"))
	}
	if err := validateRecordFields(record); err != nil {
		return nil, l.refuseState(header, err)
	}
	if err := l.validateState(&s); err != nil {
		return nil, l.refuseState(header, err)
	}
	return &s, nil
}

var errCandidateState = errors.New("earlier unpublished installation record")

func validateRecordFields(record []byte) error {
	var fields map[string]json.RawMessage
	if err := json.Unmarshal(record, &fields); err != nil {
		return err
	}
	// The writer emits every field except those explicitly tagged omitempty.
	// JSON otherwise treats missing or null scalar fields as valid zero values.
	recordType := reflect.TypeFor[state]()
	for field := range recordType.Fields() {
		name, options, _ := strings.Cut(field.Tag.Get("json"), ",")
		if name == "format" {
			continue
		}
		raw, present := fields[name]
		if !present && options == "omitempty" {
			continue
		}
		kind := field.Type.Kind()
		if !present || (bytes.Equal(raw, []byte("null")) && kind != reflect.Pointer && kind != reflect.Slice) {
			return fmt.Errorf("missing or null installation field %q", name)
		}
	}
	format, present := fields["format"]
	if !present {
		return errCandidateState
	}
	var name string
	if err := json.Unmarshal(format, &name); err != nil || name != stateFormat {
		return errors.New("invalid installation record format")
	}
	return nil
}

func (l locations) validateState(s *state) error {
	id, err := fileIdentity(l.data)
	if err != nil {
		return err
	}
	if id != s.DataID {
		return fmt.Errorf("the GridGrind data directory does not match its installation record")
	}
	for name, g := range s.Installed {
		if !g.Pins.valid() || name != installlayout.Generation(g.Pins.Version, g.Pins.ArchiveSHA) {
			return fmt.Errorf("invalid GridGrind generation %q", name)
		}
		if err := validateInventory(g.Entries); err != nil {
			return err
		}
	}
	if s.BootstrapTemp == "" && s.BootstrapInBin {
		return fmt.Errorf("invalid GridGrind bootstrap location")
	}
	if s.BootstrapTemp != "" && (!filepath.IsLocal(s.BootstrapTemp) || filepath.Base(s.BootstrapTemp) != s.BootstrapTemp ||
		!strings.HasPrefix(s.BootstrapTemp, bootstrapPrefix) || s.GenerationsID != "" || s.GenerationsTemp != "" ||
		s.Stage.Path != "" || len(s.Installed) != 0 || s.Removing || len(s.Public) != 0 ||
		s.Path != nil || s.PathApplied || s.ActiveID != "" || s.Switch != (publication{})) {
		return fmt.Errorf("invalid GridGrind bootstrap record")
	}
	for _, name := range []string{s.Active, s.Previous, s.Activating, s.StageTarget} {
		if name != "" && !installlayout.ValidGeneration(name) {
			return fmt.Errorf("unknown GridGrind generation name %q", name)
		}
	}
	if (s.Stage.Path == "") != (s.Stage.ID == "") || (s.Stage.Path == "") != (s.StageTarget == "") ||
		s.GenerationsTemp != "" && (s.GenerationsID == "" || s.GenerationsTemp == s.Stage.Path) {
		return fmt.Errorf("incomplete GridGrind stage record")
	}
	for _, name := range []string{s.Stage.Path, s.GenerationsTemp} {
		if name != "" && (filepath.Base(name) != name || !provisionalStageName(name)) {
			return fmt.Errorf("invalid GridGrind stage name")
		}
	}
	l.bin = s.Bin
	if err := l.validate(); err != nil {
		return err
	}
	if s.PrivateBinID != "" && !l.privateBin() {
		return fmt.Errorf("invalid private command directory in the GridGrind installation record")
	}
	for _, name := range []string{s.Active, s.Previous, s.Activating} {
		if _, ok := s.Installed[name]; name != "" && !ok {
			return fmt.Errorf("unrecorded selected generation %q", name)
		}
	}
	publicPaths := []string{l.command()}
	if runtime.GOOS == "windows" {
		publicPaths = []string{filepath.Join(l.bin, installlayout.Binding), l.command()}
	}
	if (len(s.Public) != 0 || s.Active != "" || s.Activating != "") && len(s.Public) != len(publicPaths) {
		return fmt.Errorf("invalid public command inventory")
	}
	for index, item := range s.Public {
		if !validPublication(item, publicPaths[index], l.bin) {
			return fmt.Errorf("invalid GridGrind command publication")
		}
	}
	if (s.Switch != (publication{}) || s.Active != "" || s.Activating != "") && !validPublication(s.Switch, filepath.Join(l.data, installlayout.Active), l.transactionWork()) {
		return fmt.Errorf("invalid GridGrind selector publication")
	}
	if s.Path != nil && runtime.GOOS != "windows" {
		return fmt.Errorf("unexpected Windows PATH record")
	}
	return nil
}

func validPublication(item publication, destination, temporaryDirectory string) bool {
	return item.Command.ID != "" && item.Command.Path == destination &&
		filepath.Dir(item.Temporary) == temporaryDirectory &&
		strings.HasPrefix(filepath.Base(item.Temporary), ".gridgrind-publish-") &&
		filepath.Clean(item.Temporary) == item.Temporary
}

func (l locations) save(s *state) error {
	if err := l.checkTransactionWork(s); err != nil {
		return err
	}
	return l.writeState(s, l.transactionWork(), true)
}

func (l locations) writeState(s *state, work string, replace bool) error {
	file, err := os.CreateTemp(work, ".record-*")
	if err != nil {
		return err
	}
	name := file.Name()
	defer os.Remove(name)
	s.Format = stateFormat
	err = json.NewEncoder(file).Encode(s)
	if closeErr := file.Close(); err == nil {
		err = closeErr
	}
	if err != nil {
		return err
	}
	return publishPath(name, filepath.Join(l.data, stateName), replace)
}

func (l locations) scratch() string {
	return filepath.Join(l.data, scratchName)
}

func refuseScratch(path string) error {
	return fmt.Errorf("cannot verify GridGrind work at %q. Move it outside the GridGrind data directory, then retry", path)
}

func verifyScratchIdentity(path, expected string) error {
	id, err := fileIdentity(path)
	if err != nil {
		return err
	}
	if id != expected {
		return refuseScratch(path)
	}
	return nil
}

func (l locations) checkScratch(s *state) error {
	return verifyScratchIdentity(l.scratch(), s.ScratchID)
}

// Validate pending objects against their identities in the saved state.
// A name or an inventory observed after interruption cannot prove creation.
func (l locations) inspectScratch(s *state) error {
	if err := l.checkScratch(s); err != nil {
		if s.Removing && errors.Is(err, os.ErrNotExist) {
			return nil
		}
		return err
	}
	entries, err := os.ReadDir(l.scratch())
	if err != nil {
		return err
	}
	for _, entry := range entries {
		if entry.Name() != transactionWorkName {
			return refuseScratch(filepath.Join(l.scratch(), entry.Name()))
		}
	}
	_, err = l.transactionExtras(s)
	return err
}

func validateInventory(entries []object) error {
	if len(entries) > maxMembers {
		return fmt.Errorf("invalid generation inventory size")
	}
	names := make(map[string]bool, len(entries))
	for _, e := range entries {
		if !filepath.IsLocal(e.Path) || filepath.Clean(e.Path) != e.Path || e.ID == "" || names[e.Path] {
			return fmt.Errorf("invalid recorded installation path %q", e.Path)
		}
		names[e.Path] = true
	}
	if !names["."] {
		return fmt.Errorf("missing generation directory identity")
	}
	return nil
}

func inventory(directory string) ([]object, error) {
	var owned []object
	err := filepath.WalkDir(directory, func(path string, entry fs.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if !entry.IsDir() && !entry.Type().IsRegular() {
			return fmt.Errorf("unsupported entry in staged generation: %q", path)
		}
		id, err := fileIdentity(path)
		if err != nil {
			return err
		}
		relative, err := filepath.Rel(directory, path)
		if err != nil {
			return err
		}
		owned = append(owned, object{Path: relative, ID: id})
		return nil
	})
	return owned, err
}

func inspectTree(directory string, entries []object, allowMissing bool) error {
	observed, err := inventory(directory)
	if errors.Is(err, os.ErrNotExist) && allowMissing {
		return nil
	}
	if err != nil {
		return err
	}
	expected := make(map[string]string, len(entries))
	for _, entry := range entries {
		expected[entry.Path] = entry.ID
	}
	for _, entry := range observed {
		if expected[entry.Path] != entry.ID {
			return fmt.Errorf("unowned or replaced installation entry %q", filepath.Join(directory, entry.Path))
		}
	}
	if !allowMissing && len(observed) != len(expected) {
		return fmt.Errorf("installation inventory is incomplete at %q", directory)
	}
	return nil
}

func deleteTree(directory string, entries []object) error {
	if err := inspectTree(directory, entries, true); err != nil {
		return err
	}
	ordered := append([]object(nil), entries...)
	sort.Slice(ordered, func(i, j int) bool {
		return len(ordered[i].Path) > len(ordered[j].Path)
	})
	for _, entry := range ordered {
		if err := removeOwned(filepath.Join(directory, entry.Path), entry.ID); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	return nil
}
