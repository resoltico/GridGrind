// Package systemcrt checks the system runtime needed by GridGrind's Windows JVM.
package systemcrt

// minimum is set by the source-built package producer from OpenJDK's selected
// MSVC toolset. Standalone transport verifiers and bundled test fixtures omit it.
var minimum string

func Check() error {
	if minimum == "" {
		return nil
	}
	return checkSystem(minimum)
}
