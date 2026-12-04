// GridGrind's native Windows launcher runs the JVM alongside its installed JAR.
package main

import (
	"errors"
	"fmt"
	"io"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
)

func launch(home string, arguments []string, input io.Reader, output, diagnostics io.Writer) error {
	java := filepath.Join(home, "runtime", "bin", "java.exe")
	jar := filepath.Join(home, "lib", "gridgrind.jar")
	command := exec.Command(java, append([]string{"-jar", jar}, arguments...)...)
	command.Stdin, command.Stdout, command.Stderr = input, output, diagnostics
	return command.Run()
}

func main() {
	executable, err := os.Executable()
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	// The JVM shares the console and receives interrupts directly. Keep the
	// launcher alive so it can return the child's status after the event.
	interrupts := make(chan os.Signal, 1)
	signal.Notify(interrupts, os.Interrupt)
	err = launch(filepath.Dir(filepath.Dir(executable)), os.Args[1:], os.Stdin, os.Stdout, os.Stderr)
	signal.Stop(interrupts)
	var failed *exec.ExitError
	switch {
	case errors.As(err, &failed):
		os.Exit(failed.ExitCode())
	case err != nil:
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}
