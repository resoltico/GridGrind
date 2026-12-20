# Build and qualify portable packages

Use this guide to build packages, verify the inputs and run the native qualification controls.
For installation, updates and removal, use the [portable install guide](PORTABLE_INSTALL.md).
The [release guide](RELEASING.md) covers preparation, review and publication.

## Common inputs

Use the Python version declared in the tooling configuration and the exact Go version in the
installer module. Build or obtain one retained JAR and verify its trusted SHA-256. Use its
`Implementation-Version` for every package. Keep the matching source, legal files, Go
toolchain source and locked Go dependency source with the release evidence.
[Python requirement](../pyproject.toml) · [Go requirement](../release/installer/go.mod)

The target table owns the native architectures, archive formats, runtime vendors and
publication gates. Fetch the exact runtime archives and verification metadata for the chosen
target. macOS, Linux and containers use the pinned Temurin release. Windows uses Liberica.
[Target table](../release_tooling/portable_targets.py) · [Temurin pins](../release/container-runtime.properties) · [Liberica pins](../release/windows-runtime.properties)

The [distribution threat model](DISTRIBUTION_THREAT_MODEL.md) defines the installation,
acquisition and activation guarantees. The [CI source gates](DEVELOPER.md#ci-and-cache-ownership)
check distribution tooling and the shared Go installer.

## macOS ARM64

On a native Apple Silicon Mac, set `version` to the retained JAR's implementation version,
`jar` to that JAR, `jar_sha` to its lowercase hexadecimal SHA-256 and `vendor_dir` to the
directory containing the pinned Temurin JRE, metadata and checksum assets. Choose a new
candidate directory.

```sh
python3 -B -m release_tooling.portable_macos build --version "$version" \
  --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" \
  --output "$local_candidate"
shasum -a 256 "$local_candidate/portable-candidate.json"
```

Record the receipt digest through a separate trusted channel. Verify the archive and native
installer independently. Supply the pinned full reference JDK for the workbook comparison.

```sh
python3 -B -m release_tooling.portable_macos verify --version "$version" \
  --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" \
  --output "$local_candidate" --receipt-sha256 "$trusted_receipt_sha"
go -C release/installer test -count=1 -v ./...
python3 -B -m release_tooling.qualify_portable_macos --candidate "$local_candidate" \
  --receipt-sha256 "$trusted_receipt_sha" --jdk-home "$reference_jdk_home" \
  --evidence "$new_evidence_dir"
```

The producer verifies the reconstructed inventory and vendor runtime signature. The hosted
native rehearsal checks for macOS 15 ARM64 on APFS before running. It executes the detached native installer after
command-line transfer and verifies that a protected prior layout remains usable after a
refused candidate install or uninstall. It removes that layout with its matching installer, then exercises
candidate install, identical reinstall and offline uninstall. Workbook checks compare the
installed and extracted launchers with the full reference JDK and record native-access and
final-field denial controls.
[Native rehearsal workflow](../.github/workflows/posix-lifecycle-rehearsal.yml)

## Linux

Set `version`, `jar` and `jar_sha` from the measured JAR. Put the pinned Linux vendor assets
in `vendor_dir`, and choose an existing private output directory `out`. Keep the installer
JSON receipts with the artifacts.

```sh
for target in linux-x64 linux-arm64; do
    archive="$out/gridgrind-$version-$target.tar.gz"
    python3 -B -m release_tooling.portable_linux build --target "$target" --version "$version" \
        --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" --archive "$archive" || exit
    archive_sha=$(shasum -a 256 "$archive") || exit
    python3 -B -m release_tooling.portable_linux installer --target "$target" --version "$version" \
        --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" --archive "$archive" \
        --archive-sha256 "${archive_sha%% *}" --installer "$out/install-gridgrind-$target" \
        > "$out/$target.json" || exit
done
```

The native rehearsals run the installer as an unprivileged user on local ext4 with Docker
networking disabled. In checkout rehearsal mode, give the Linux target preparer the JAR stage
directory containing `gridgrind.jar` and its `SHA256SUMS`, the producing commit, and the trusted
JAR digest with its `sha256:` prefix. Run on a Docker host matching the selected Linux
architecture. Use the fixture image and the Temurin and font test image configured in the
native rehearsal workflow. The preparer runs both lifecycle and workbook checks when given
`--workbook-image`.
[Linux target preparer](../release_tooling/prepare_linux_target.py) · [Native rehearsal workflow](../.github/workflows/posix-lifecycle-rehearsal.yml)

The workbook control compares installed and direct application runs. It records the actual Java
executable and JVM properties, the loaded runtime library and strict JVM settings. It checks
recipe files, occupied paths, workbook parts and font preview, signatures after decryption and
provider realm reclamation. Preserve the native transcript, archive hashes and image digest
together. To replay a run that used the retained runtime OCI image, verify and load its archive
using `docker image load --input /path/to/runtime.oci.tar`. Pass the recorded OCI index digest
to the workbook control's `--image` option.
[Linux workbook control](../release_tooling/qualify_linux_workbooks.py) · [Strict JVM control](../release_tooling/tests/qualify_strict_jvm.py)

## Windows

Both Windows architectures use the BellSoft Liberica GA JRE. It provides signed native
runtime executables and corresponding source at the pinned OpenJDK update level. The pinned
Temurin GA release covers macOS, Linux and containers and has no Windows ARM64 JRE. The vendor
tracking issue defines when to evaluate a common runtime vendor again.
[Vendor tracking](https://github.com/resoltico/GridGrind/issues/283)

The packager strips app-local Microsoft VC++ and UCRT DLLs and rejects package inputs containing
them. Redistribution requires a separate maintainer decision. GridGrind checks the native
system VC++ v14 runtime before installing and before starting Java. The minimum derives from
the Microsoft DLL versions in the vendor JRE. The uninstaller works offline after the system
runtime has been removed.
[Microsoft Visual C++ Redistributable](https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist)

On each native Windows build host, give the driver the retained JAR directory containing
`gridgrind.jar` and `SHA256SUMS`. It fetches the pinned Liberica runtime, standard
corresponding-source archive and target SBOM. The full vendor source archive also carries
OpenJFX, which these JREs omit.
[Windows runtime pins](../release/windows-runtime.properties)

```powershell
python -B -m release_tooling.qualify_windows_workbooks $RetainedJarDir --evidence $NewEvidenceDir
```

The driver independently verifies the ZIP and installer against their input bytes. It
requires Valid Authenticode signatures from BellSoft on every packaged runtime PE, then
compares installed and direct workbook outcomes, exercises marked archive handling and
uninstalls. The negative controls require the signature check to reject an unsigned image
and the packager to reject an injected Microsoft runtime DLL. The transcript records the
runner's ANSI code page and the result of a non-ASCII request path. Keep the verified source
archive, target SBOM and native transcript together.
[Native Windows workflow](../.github/workflows/windows-native-rehearsal.yml)

The Go transport verifier checks the archive length, SHA-256, version, native target and
retained JAR digest. It checks member names, structure and PE architecture of the launcher
and private JVM.

```sh
go -C release/installer run . verify \
    --archive "$archive" --bytes "$archive_bytes" --sha256 "$archive_sha" \
    --version "$version" --target "$target" --jar-sha256 "$jar_sha"
```

### Windows desktop qualification kit

Use the `gated-windows-desktop-kit-<arch>-<version>-<run>-<attempt>` artifacts from the
Release workflow's `prepare` operation. Each contains the verified ZIP, installer, checksums
and a manifest linking the assets to that run's retained release JAR. Verify the manifest
digest through a separate trusted channel. The native rehearsal exercises the same package
checks, including independent reconstruction of the Deflate-compressed ZIP. The release
candidate excludes the gated kits from publication.
[Windows desktop qualification](https://github.com/resoltico/GridGrind/issues/280)

## Bootstrap generation

Collect the matching POSIX installers, packages and receipts from one candidate. Include
`portable-candidate.json` for macOS and the Linux installer-mode receipts named for each Linux
target. On Apple Silicon, pass the trusted retained JAR, its SHA-256 and the pinned vendor
inputs. The generator verifies each exact package and its bound installer.

```sh
python3 -B -m release_tooling.portable_bootstrap --version "$version" --assets "$out" \
    --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" > "$out/install.sh"
```

With a native ARM64 Docker engine, set `image` to the fixture image pinned in the native
rehearsal workflow and pull it. The offline fixture downloader exercises installation and
removal with executable and non-executable temporary mounts.

```sh
sh scripts/tests/qualify_linux_tmpfs.sh "$out" "$version" "$image"
```

For Windows bootstrap generation and host acquisition checks, use the
[Windows bootstrap guide](../release/portable-windows/bootstrap/README.md).
