package main

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"time"

	"gridgrind/installer/internal/installlayout"
	"gridgrind/installer/internal/systemcrt"
)

const errInstallationBusy = operationRefusal("Another GridGrind installer is operating on this location or a related installation. Retry after it finishes.")

func (l locations) generation(name string) string {
	return filepath.Join(l.data, installlayout.Generations, name)
}

func (l locations) stageCommand(directory, name string, contents []byte, target, source string, mark []byte) (publication, error) {
	file, err := os.CreateTemp(directory, ".gridgrind-publish-*")
	if err != nil {
		return publication{}, err
	}
	temp := file.Name()
	defer func() {
		if err != nil {
			os.Remove(temp)
		}
	}()
	switch {
	case target != "":
		if err = file.Close(); err == nil {
			err = os.Remove(temp)
		}
		if err == nil {
			err = os.Symlink(target, temp)
		}
	case source != "":
		var input *os.File
		input, err = openArchiveSource(source)
		if err == nil {
			_, err = io.Copy(file, input)
			input.Close()
		}
		err = errors.Join(err, file.Close())
		if err == nil {
			err = applyArchiveMark(temp, mark)
		}
	default:
		_, err = file.Write(contents)
		err = errors.Join(err, file.Close())
	}
	if err != nil {
		return publication{}, err
	}
	id, err := fileIdentity(temp)
	return publication{Temporary: temp, Command: object{Path: name, ID: id}}, err
}

func (p publication) apply(replace bool) error {
	if id, err := fileIdentity(p.Command.Path); err == nil && id == p.Command.ID {
		return nil
	}
	if id, err := fileIdentity(p.Temporary); err != nil || id != p.Command.ID {
		return fmt.Errorf("cannot resume GridGrind publication at %q", p.Command.Path)
	}
	return publishPath(p.Temporary, p.Command.Path, replace)
}

func (l locations) newPublic(generationPath string, mark []byte) ([]publication, error) {
	if runtime.GOOS != "windows" {
		target := filepath.Join(l.data, installlayout.Active, "bin", installlayout.POSIXLauncher)
		p, err := l.stageCommand(l.bin, l.command(), nil, target, "", nil)
		return []publication{p}, err
	}
	binding := filepath.Join(l.bin, installlayout.Binding)
	sidecar, err := l.stageCommand(l.bin, binding, []byte(l.data+"\n"), "", "", nil)
	if err != nil {
		return nil, err
	}
	dispatcher, err := l.stageCommand(l.bin, l.command(), nil, "", filepath.Join(generationPath, "bin", installlayout.Launcher), mark)
	if err != nil {
		return nil, errors.Join(err, removeOwned(sidecar.Temporary, sidecar.Command.ID))
	}
	return []publication{sidecar, dispatcher}, nil
}

func (l locations) newSelector(name string) (publication, error) {
	destination := filepath.Join(l.data, installlayout.Active)
	if runtime.GOOS == "windows" {
		return l.stageCommand(l.transactionWork(), destination, []byte(name+"\n"), "", "", nil)
	}
	return l.stageCommand(l.transactionWork(), destination, nil, filepath.Join(installlayout.Generations, name), "", nil)
}

func (l locations) inspectRoot(s *state) error {
	entries, err := os.ReadDir(l.data)
	if err != nil {
		return err
	}
	for _, entry := range entries {
		name := entry.Name()
		switch {
		case name == stateName, name == installlayout.Active, name == installlayout.Generations,
			name == scratchName:
		case runtime.GOOS == "windows" && l.bin == filepath.Join(l.data, "bin") && name == "bin":
		default:
			return fmt.Errorf("unexpected entry in GridGrind data directory: %q", name)
		}
	}
	container := l.generation("")
	id, err := fileIdentity(container)
	if errors.Is(err, os.ErrNotExist) && (s.Removing || s.GenerationsID == "" || s.GenerationsTemp != "") {
		return nil
	}
	if err != nil {
		return err
	}
	if id != s.GenerationsID {
		return fmt.Errorf("the GridGrind generations directory was replaced")
	}
	generations, err := os.ReadDir(container)
	if err != nil {
		return err
	}
	for _, name := range []string{s.Active, s.Previous, s.Activating} {
		if name == "" || s.Removing {
			continue
		}
		if _, err := fileIdentity(l.generation(name)); err != nil {
			return fmt.Errorf("selected generation is unavailable: %w", err)
		}
	}
	if !s.Removing && s.Active != "" && s.Activating == "" {
		active := filepath.Join(l.data, installlayout.Active)
		if id, err := fileIdentity(active); err != nil || id != s.ActiveID {
			return fmt.Errorf("the GridGrind active selector is missing or replaced")
		}
	}
	for _, entry := range generations {
		record, ok := s.Installed[entry.Name()]
		if !ok {
			return fmt.Errorf("unowned GridGrind generation %q", entry.Name())
		}
		allowMissing := s.Removing || entry.Name() != s.Active && entry.Name() != s.Previous && entry.Name() != s.Activating
		if err := inspectTree(l.generation(entry.Name()), record.Entries, allowMissing); err != nil {
			return err
		}
	}
	return nil
}

func (l locations) recoverStage(s *state) error {
	if s.Stage.Path == "" {
		return nil
	}
	stage := filepath.Join(l.transactionWork(), s.Stage.Path)
	installed, complete := s.Installed[s.StageTarget]
	if complete {
		if err := inspectTree(l.generation(s.StageTarget), installed.Entries, false); err != nil {
			if !errors.Is(err, os.ErrNotExist) {
				return err
			}
			if err := inspectTree(stage, installed.Entries, false); err != nil {
				return err
			}
			if err := publishPath(stage, l.generation(s.StageTarget), false); err != nil {
				return err
			}
		}
		// The stage record also identifies a published generation that has
		// yet to be assigned an activation record.
		return nil
	}
	if err := discardStage(l.transactionWork(), s.TransactionWorkID, s.Stage); err != nil {
		return err
	}
	s.Stage, s.StageTarget = object{}, ""
	return l.save(s)
}

func smoke(ctx context.Context, generation string, pins identity) error {
	if err := checkStagedJava(generation); err != nil {
		return err
	}
	launcher := installlayout.POSIXLauncher
	if runtime.GOOS == "windows" {
		launcher = installlayout.Launcher
	}
	checkCtx, cancel := context.WithTimeout(ctx, 30*time.Second)
	defer cancel()
	command := exec.CommandContext(checkCtx, filepath.Join(generation, "bin", launcher), "version", "--format", "structured")
	var output bytes.Buffer
	command.Stdout = &output
	command.WaitDelay = time.Second
	// Wait receives the cancellation result before returning from Run.
	// Keep the cause of the kill separate from an independent launcher failure.
	var killedFor error
	kill := command.Cancel
	command.Cancel = func() error {
		cause := context.Cause(checkCtx)
		err := kill()
		if err == nil {
			killedFor = cause
		}
		return err
	}
	if err := command.Run(); err != nil {
		if err == context.Canceled {
			return context.Cause(checkCtx)
		}
		if interrupted, ok := killedFor.(installerSignal); ok {
			var failure *exec.ExitError
			if errors.As(err, &failure) {
				if status, ok := failure.Sys().(syscall.WaitStatus); ok && status.Signal() == syscall.SIGKILL {
					return interrupted
				}
			}
		}
		return fmt.Errorf("staged GridGrind version check: %w", err)
	}
	var report struct {
		Version string `json:"version"`
	}
	if err := json.Unmarshal(output.Bytes(), &report); err != nil || report.Version != pins.Version {
		return fmt.Errorf("staged launcher reports a version other than %s", pins.Version)
	}
	return nil
}

func (l locations) stage(ctx context.Context, s *state, file *os.File, pins identity, mark []byte) error {
	stage, err := os.MkdirTemp(l.transactionWork(), ".stage-*")
	if err != nil {
		return err
	}
	id, err := fileIdentity(stage)
	if err != nil {
		return err
	}
	s.Stage, s.StageTarget = object{filepath.Base(stage), id}, installlayout.Generation(pins.Version, pins.ArchiveSHA)
	if err := l.save(s); err != nil {
		return err
	}
	if err := extractArchive(file, pins, stage, mark); err != nil {
		return errors.Join(err, l.recoverStage(s))
	}
	err = smoke(ctx, stage, pins)
	if err == nil {
		err = context.Cause(ctx)
	}
	if err != nil {
		if recoveryErr := l.recoverStage(s); recoveryErr != nil {
			return errors.Join(err, recoveryErr)
		}
		return err
	}
	entries, err := inventory(stage)
	if err != nil {
		return err
	}
	s.Installed[s.StageTarget] = generation{Pins: pins, Entries: entries}
	if err := l.save(s); err != nil {
		return err
	}
	return l.recoverStage(s)
}

func (l locations) completeActivation(s *state) error {
	if s.Activating != "" {
		active, err := fileIdentity(s.Switch.Command.Path)
		if err == nil && active != s.ActiveID && active != s.Switch.Command.ID || err != nil && !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("the active selector changed before activation")
		}
		if err := s.Switch.apply(s.Active != ""); err != nil {
			return err
		}
		s.Previous, s.Active, s.Activating = s.Active, s.Activating, ""
		s.ActiveID = s.Switch.Command.ID
		if err := l.save(s); err != nil {
			return err
		}
	}
	for _, item := range s.Public {
		if err := item.apply(false); err != nil {
			return err
		}
	}
	return nil
}

func (l locations) prune(s *state, output io.Writer) error {
	for name, release := range s.Installed {
		if name == s.Active || name == s.Previous || name == s.StageTarget {
			continue
		}
		err := checkGenerationIdle(l.generation(name))
		if err == nil || errors.Is(err, os.ErrNotExist) {
			err = deleteTree(l.generation(name), release.Entries)
		}
		if isInUse(err) {
			fmt.Fprintf(output, "GridGrind version %s is in use. Pruning will retry at the next operation.\n", release.Pins.Version)
			continue
		}
		if err != nil {
			return err
		}
		delete(s.Installed, name)
		if err := l.save(s); err != nil {
			return err
		}
	}
	return nil
}

func (l locations) refuseOccupiedCommand() error {
	for _, path := range []string{l.command(), filepath.Join(l.bin, installlayout.Binding)} {
		if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("GridGrind command location is occupied at %q", path)
		}
	}
	return nil
}

func (l locations) begin(dataCreated, binCreated bool) (*state, error) {
	s, err := l.read()
	if !errors.Is(err, os.ErrNotExist) {
		return s, err
	}
	entries, err := os.ReadDir(l.data)
	if err != nil {
		return nil, err
	}
	for _, entry := range entries {
		if entry.Name() == scratchName {
			return nil, refuseScratch(l.scratch())
		}
		if entry.IsDir() && l.privateBin() && entry.Name() == "bin" {
			continue
		}
		return nil, fmt.Errorf("GridGrind data directory contains unowned entry %q", entry.Name())
	}
	if err := l.refuseOccupiedCommand(); err != nil {
		return nil, err
	}
	id, err := fileIdentity(l.data)
	if err != nil {
		return nil, err
	}
	s = &state{Schema: stateSchema, DataID: id, DataCreated: dataCreated,
		Bin: l.bin, Installed: make(map[string]generation)}

	if binCreated && l.privateBin() {
		s.PrivateBinID, err = fileIdentity(l.bin)
		if err != nil {
			return nil, err
		}
	}
	if err := l.recordBootstrap(s); err != nil {
		return nil, err
	}
	if err := l.finishBootstrap(s); err != nil {
		return nil, err
	}
	return s, nil
}

func (l locations) prepareGenerations(s *state) error {
	destination := l.generation("")
	if s.GenerationsID == "" {
		if _, err := os.Lstat(destination); !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("unowned GridGrind generations directory at %q", destination)
		}
		temporary, err := os.MkdirTemp(l.transactionWork(), ".stage-*")
		if err != nil {
			return err
		}
		id, err := fileIdentity(temporary)
		if err != nil {
			return err
		}
		s.GenerationsID, s.GenerationsTemp = id, filepath.Base(temporary)
		if err := l.save(s); err != nil {
			return err
		}
	}
	if s.GenerationsTemp == "" {
		return nil
	}
	prepared := publication{
		Temporary: filepath.Join(l.transactionWork(), s.GenerationsTemp),
		Command:   object{Path: destination, ID: s.GenerationsID},
	}
	if err := prepared.apply(false); err != nil {
		return err
	}
	s.GenerationsTemp = ""
	return l.save(s)
}

func (l locations) checkExistingState() error {
	if err := prepareDirectory(l.data, false); errors.Is(err, os.ErrNotExist) {
		return nil
	} else if err != nil {
		return err
	}
	_, err := l.read()
	if errors.Is(err, os.ErrNotExist) {
		return nil
	}
	return err
}

func installRelease(ctx context.Context, l locations, archive string, pins identity, output io.Writer) error {
	if err := l.refuseOldState(); err != nil {
		return err
	}
	if err := l.validate(); err != nil {
		return err
	}
	if err := l.checkExistingState(); err != nil {
		return err
	}
	if runtime.GOOS == "windows" {
		if err := systemcrt.Check(); err != nil {
			return err
		}
	}
	return withVerifiedArchive(archive, pins, func(file *os.File, mark []byte) error {
		return installVerifiedRelease(ctx, l, file, pins, mark, output)
	})
}

func installVerifiedRelease(ctx context.Context, l locations, file *os.File, pins identity, mark []byte, output io.Writer) error {
	if err := context.Cause(ctx); err != nil {
		return err
	}
	unlock, err := lockInstallLocations(l)
	if err != nil {
		return err
	}
	defer unlock()
	dataCreated, err := createInstallDirectory(l.data)
	if err != nil {
		return err
	}
	binCreated, err := createInstallDirectory(l.bin)
	if err != nil {
		return err
	}
	dataInfo, err := os.Stat(l.data)
	if err != nil {
		return err
	}
	binInfo, err := os.Stat(l.bin)
	if err != nil {
		return err
	}
	if os.SameFile(dataInfo, binInfo) {
		return fmt.Errorf("installation data and command directories are the same directory")
	}
	if err := l.refuseOldState(); err != nil {
		return err
	}
	s, err := l.begin(dataCreated, binCreated)
	if err != nil {
		return err
	}
	if s.Removing || s.Bin != l.bin {
		return fmt.Errorf("finish removing the existing GridGrind installation before changing its command directory")
	}
	if err := l.finishBootstrap(s); err != nil {
		return err
	}
	if err := l.inspectScratch(s); err != nil {
		return err
	}
	if err := l.prepareGenerations(s); err != nil {
		return err
	}
	if err := l.inspectRoot(s); err != nil {
		return err
	}
	if err := l.recoverTransactionWork(s); err != nil {
		return err
	}
	if err := l.recoverStage(s); err != nil {
		return err
	}
	if s.Active != "" || s.Activating != "" {
		if err := l.completeActivation(s); err != nil {
			return err
		}
	} else if err := l.refuseOccupiedCommand(); err != nil {
		return err
	}
	name := installlayout.Generation(pins.Version, pins.ArchiveSHA)
	for known, g := range s.Installed {
		if pins.Version == g.Pins.Version && known != name {
			return fmt.Errorf("different bytes already own GridGrind version %s", pins.Version)
		}
	}
	_, installed := s.Installed[name]
	if installed && s.StageTarget != name {
		if err := l.registerPath(s, output); err != nil {
			return err
		}
		if err := l.markInstalled(s, name, mark); err != nil {
			return err
		}
		if err := l.prune(s, output); err != nil {
			return err
		}
		if name == s.Active {
			return l.reportInstall(output, "GridGrind is already installed.")
		}
		return l.reportInstall(output, fmt.Sprintf("GridGrind version %s is already retained.", pins.Version))
	}
	if installed {
		if err := l.markInstalled(s, name, mark); err != nil {
			return err
		}
	} else if err := l.stage(ctx, s, file, pins, mark); err != nil {
		return err
	} else if len(s.Public) != 0 && len(mark) != 0 {
		if err := applyArchiveMark(l.command(), mark); err != nil {
			return err
		}
	}
	if err := context.Cause(ctx); err != nil {
		return err
	}
	switcher, err := l.newSelector(name)
	if err != nil {
		return err
	}
	s.Activating, s.Switch = name, switcher
	s.Stage, s.StageTarget = object{}, ""
	if len(s.Public) == 0 {
		s.Public, err = l.newPublic(l.generation(name), mark)
		if err != nil {
			return err
		}
	}
	if err := l.save(s); err != nil {
		return err
	}
	if err := l.completeActivation(s); err != nil {
		return err
	}
	if err := l.registerPath(s, output); err != nil {
		return err
	}
	if err := l.prune(s, output); err != nil {
		return err
	}
	return l.reportInstall(output, "GridGrind is installed.")
}

type installReportError struct{ error }

func (l locations) reportInstall(output io.Writer, message string) error {
	if _, err := fmt.Fprintf(output, "%s\nCommand: %s\n", message, l.command()); err != nil {
		return installReportError{err}
	}
	if hint := pathHint(l.bin); hint != "" {
		if _, err := fmt.Fprintln(output, hint); err != nil {
			return installReportError{err}
		}
	}
	return nil
}

func (l locations) markInstalled(s *state, name string, mark []byte) error {
	if len(mark) == 0 {
		return nil
	}
	for _, entry := range s.Installed[name].Entries {
		switch strings.ToLower(filepath.Ext(entry.Path)) {
		case ".exe", ".dll", ".jar":
			if err := applyArchiveMark(filepath.Join(l.generation(name), entry.Path), mark); err != nil {
				return err
			}
		}
	}
	if len(s.Public) != 0 {
		return applyArchiveMark(l.command(), mark)
	}
	return nil
}
