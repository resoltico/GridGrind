# Build and test portable packages locally

The released Apple Silicon installer is documented in [Install GridGrind on Apple Silicon](PORTABLE_MACOS.md). The Linux package and quick installer commands below are for local qualification. Use a single retained application JAR and its trusted SHA-256 for every package. Keep the existing direct JAR, generic launcher archives, OCI images and corresponding-source assets from that same producer.

## Linux packages

Use the [release tooling Python version](../pyproject.toml) and the exact Go version in [the installer module](../release/portable-linux/installer/go.mod). Obtain the Java runtime archives, release metadata and publisher checksum files pinned in [container-runtime.properties](../release/container-runtime.properties). Retain the matching Temurin source and build archives, the Go toolchain source and its license, and the locked Go dependency source and license with release materials.

Run the following from the repository root. Set `version` to the version inside the retained JAR, `jar` and `jar_sha` to the JAR path and trusted digest, and `vendor_dir` and `out` to existing private directories.

```sh
for target in linux-x64 linux-arm64; do
    archive="$out/gridgrind-$version-$target.tar.gz"
    python3 -m release_tooling.portable_linux build --target "$target" --version "$version" \
        --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" --archive "$archive" || exit
    archive_sha=$(shasum -a 256 "$archive") || exit
    python3 -m release_tooling.portable_linux installer --target "$target" --version "$version" \
        --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" --archive "$archive" \
        --archive-sha256 "${archive_sha%% *}" --installer "$out/install-gridgrind-$target" || exit
done
```

The installer builds from the checked archive and embeds its hash, length, version, inventory hash and JAR hash. Use the resulting JSON records to identify the exact bytes under test. An offline user needs the verified installer and matching archive for installation, and just the verified installer for removal.

## Linux install and test

Start with native Ubuntu 26.04, glibc and local ext4. Use physical directories with account ownership and no extended ACLs. Installation and generation publication use qualified local ext4. Archive intake and private verification may also use tmpfs under the standard root-owned, sticky `/tmp`, including a `noexec` mount. The installer creates missing default components under your home directory after checking it and the archive. For a custom location, choose an existing owned directory and supply the same `--install-dir` for install, update and removal. An explicit `TMPDIR` must pass the same intake checks.

After verifying the saved installer and archive, run the matching helper. This example uses ARM64.

```sh
./install-gridgrind-linux-arm64 --archive "./gridgrind-$version-linux-arm64.tar.gz"
"$HOME/.local/bin/gridgrind" version --format structured
./install-gridgrind-linux-arm64 --uninstall
```

The helper prints the absolute command path. To use `gridgrind` by name, put the bin directory first on PATH in your shell. The launcher forwards the current working directory, arguments, streams and process status to the bundled Java executable. Java option environment variables have the same effect as they do with a direct Java invocation. Native recipe publication requires a UTF-8 locale such as `C.UTF-8`.

Use the matching installer and archive to activate another version. All verified generations stay available until removal. Wait for running GridGrind jobs to finish before removal. If removal is interrupted after the journal is written, use `--uninstall` again in the same bin. If an installer was killed while holding its lock, check for ongoing activity before removing only the empty `.gridgrind-install.lock` with `rmdir`. Inspect any staging left by the interrupted operation.

## POSIX quick bootstrap

Collect the macOS and Linux packages and helpers from one candidate into a private directory. Include the macOS `portable-candidate.json` and the Linux installer-mode JSON records saved as `linux-x64.json` and `linux-arm64.json`. On Apple Silicon, pass the trusted retained JAR, its SHA-256 and the pinned vendor inputs to the [bootstrap generator](../release_tooling/portable_bootstrap.py). It independently checks each package and verifies that the corresponding helper pins those exact bytes.

```sh
python3 -m release_tooling.portable_bootstrap --version "$version" --assets "$out" \
    --jar "$jar" --jar-sha256 "$jar_sha" --vendor-dir "$vendor_dir" > install.sh
```

The [quick command](../release/portable-posix/quick-install.sh) is the shell body for the eventual published paste block. It requires curl 8.4.0 or later so the transfer can stop at its size limit even without a Content-Length header. The Linux bootstrap uses `findmnt` and `sha256sum` and downloads the executable helper into a private directory on the executable ext4 mount containing your home or explicit bin. It cleans that directory when it exits. For a local qualification, use an HTTPS fixture or explicitly authorized fixed-tag staging. The released `v0.79.0` assets use the saved macOS installer.

With a native ARM64 Docker engine, set `image` to the fixture image pinned in the
[native rehearsal workflow](../.github/workflows/posix-lifecycle-rehearsal.yml) and pull it. Run
`sh scripts/tests/qualify_linux_tmpfs.sh "$out" "$version" "$image"` to check the staged assets with
executable and `noexec` tmpfs mounts. The test uses a fixture downloader with networking disabled.

## Native target role preflight

The preparation workflow uploads the Linux delivery before making a small retained-JAR artifact. The small artifact records the Linux delivery's service ID, digest, and manifest hash. [The target role preflight](../release_tooling/release_targets.py) checks both downloaded roles and all five native roles against the protected-main source and job attempt. It checks the original launcher JARs, source and OCI evidence, and native package and installer witnesses. The preflight shares the bootstrap's POSIX package and installer verifier. Windows roles remain gated on strict ZIP validation and installer-to-archive binding.

Each Linux preparation job authenticates that small artifact, builds the target package and helper,
and uploads the exact bytes with its native installed-versus-direct workbook evidence. The role also
carries the raw Linux lifecycle and private-JVM denial observations, bound to those same bytes. The
[Linux target preparer](../release_tooling/prepare_linux_target.py)
also runs in checkout rehearsal mode. The macOS preparation job retains a separate role with the same
package, helper and measured native observations used in its legacy delivery. Complete native acceptance
remains necessary for the join.

A fresh Apple Silicon job downloads the POSIX roles from the exact successful producer jobs in the
same preparation attempt. It independently checks the archives, installers and workbook observations,
and uploads the `native-posix-preflight` report under its own artifact identity. This report covers
the POSIX checks it replays. The five-target join still requires full qualification for each platform.

[The Linux workbook control](../release_tooling/qualify_linux_workbooks.py) produces structured installed and direct observations on a native Linux Docker engine. Supply a local Ubuntu 26.04 fixture image with DejaVu fonts and the Temurin test compiler through `--image`. The compiler builds the embedding probe. Both evaluation routes execute with the installed private JVM. The provider case uses the public Java embedding API, with a separate process and class path for each JAR source.

To replay a run that used the retained runtime OCI image, verify the saved archive checksum against the delivery inventory and restore it with `docker image load --input /path/to/runtime.oci.tar`. Pass the recorded OCI index digest to `--image`. Keep that digest alongside the archive checksum and native qualification logs so a Docker cache reset still allows an exact replay.

For each invocation the runner records the live Java executable, JVM properties, runtime library load, process ID and strict options. The verifier matches these to the qualified archive and installed runtime path. It checks recipe files and the occupied-target marker, workbook parts and font preview, the signature on the decrypted copy of the exact encrypted workbook, and provider realm isolation and reclamation. [The strict JVM control](../release_tooling/tests/qualify_strict_jvm.py) exercises override traces and independent native-access and final-field probes. These controls cover part of A9. Complete native acceptance evidence is required for qualification.

Use `python3 -B -m release_tooling.release_targets verify --assemble DIRECTORY` to run the join and assemble a local candidate after complete qualification. The join preserves the Linux delivery, including the original Linux checksums under `evidence/linux-stage-SHA256SUMS`, and generates `assets/SHA256SUMS` for the joined assets. Use `verify --candidate REFERENCE` to independently download and check that candidate against all seven input artifact roles. These operations have synthetic service tests. The legacy macOS publisher uses its existing delivery format. Hosted Windows role producers, independent hosted QA, and a five-target publisher remain outstanding.

For a complete five-target preparation, the `seal-native` operation of the release workflow takes
the exact finished preparation run ID, attempt, version and protected-main commit. It assembles the
candidate in a separate read-only run. A fresh job downloads that exact candidate and the producer
roles and retains the `five-target-qa` receipt. The receipt binds the candidate service identity,
candidate manifest digest and independently measured qualification digest to both runs. Missing target
jobs, incomplete native qualification or a changed source fail before a candidate can be sealed.
This operation creates Actions artifacts only. The five-target publisher remains a separate release step.

## Windows feasibility probes

The [Windows ZIP verifier](../release/portable-windows/archive) checks a candidate ZIP against
its expected length, SHA-256, version, native target and retained JAR digest. Run it from that
module with the pinned Go toolchain:

```text
go run . -archive <zip-path> -bytes <zip-length> -sha256 <zip-sha256> -version <version> -target windows-x64 -jar-sha256 <jar-sha256>
```

Use `windows-arm64` for ARM64. The verifier checks the GridGrind-produced ZIP layout, Windows
member names, CRCs, archive boundaries, and PE architecture of the launcher and private JVM.
It is a package transport check. The release join still requires native installer, workbook,
vendor source and desktop policy evidence. The hosted probe workflow checks the transport and
Win32 primitives on Windows Server x64 and Windows 11 ARM64. Windows 11 x64 desktop policy
still requires evidence from a clean licensed Windows 11 25H2 desktop workstation or VM.

The [source-built OpenJDK rehearsal](../.github/workflows/windows-openjdk-rehearsal.yml)
builds the pinned OpenJDK 27.0.1.1 source with the [27u jlink backport](https://bugs.openjdk.org/browse/JDK-8394306)
separately for x64 and ARM64. Each runner records the modified upstream revision and the patch
SHA-256, preserves the patch and matching notices, and exercises the installer with the verified JRE
and retained JAR. The self-built JRE, Windows ZIP, and installer remain on the runner. A local native build can retain the tested ZIP and installer as a [desktop qualification kit](#windows-desktop-qualification-kit).
The workflow verifies the configured Microsoft DLLs against the selected inputs and native signatures,
then removes those files before staging. The packager rejects Microsoft runtime DLLs in the package
input. Each architecture links the JRE a second time from the same built JMODs and checks that the
module image SHA-256 agrees before packaging.

The source-built installer and launcher require the native [Microsoft Visual C++ v14 Redistributable](https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist)
at or above the build's selected MSVC toolset version. Users or their administrators install that
prerequisite separately. The installer checks the Windows system directory before staging, and
the launcher checks it before starting Java. The installer can remove GridGrind offline even
if the Microsoft runtime was removed. Windows releases still require matching corresponding source,
toolchain provenance, and evidence covering the material carried in the final binaries.

To collect the Windows OpenJDK corresponding source locally, use the exact upstream `.tar.gz` from
the [Windows build recipe](../scripts/rehearse-windows-openjdk.sh) at the GridGrind revision that built
the runtime. Run this from the GridGrind checkout, substituting the recorded full commit and paths.

```sh
python3 -m release_tooling.windows_openjdk_sources --revision "$BUILD_COMMIT" \
  --openjdk-archive "$OPENJDK_SOURCE_ARCHIVE" --output windows-openjdk-corresponding-source.tar
```

The bundle includes the unchanged upstream archive, exact patch, license notices, and committed
build script and workflow. Its `provenance.json` records the build revision and patched runtime identity.
After unpacking the bundle, run `sha256sum --check SHA256SUMS` or `shasum -a 256 -c SHA256SUMS`.
To reconstruct the modified source, unpack `openjdk-source.tar.gz` and run `git apply` from that source
directory with the bundled
`release/portable-windows/openjdk-source.patch`. The pinned recipe records the boot JDK downloads
and native toolchain settings needed for the build.

A qualification build can also seal one offline archive into the native executable. Set the Go
linker variable `main.packagePins` to a JSON object with `target`, `version`, `bytes`,
`archiveSha256`, and `jarSha256` from the exact retained package. Run the resulting native
executable with `install -archive ZIP`. It uses `%LOCALAPPDATA%\Programs\GridGrind\bin`.
To select a custom location, add `-install-dir PARENT` and use an existing local NTFS directory
owned by the current account and granting access only to that account, SYSTEM, or Administrators.
The installer prints a stable `gridgrind.exe` path. Repeat the command with a matching sealed
installer and ZIP to update, reinstall, or select an older version. The installer keeps verified
generations and refuses different bytes claiming a version that is already installed.

The source-built desktop qualification installer accepts the downloaded ZIP's existing
`Zone.Identifier` stream and refuses other named streams. It preserves those exact bytes on
the dispatcher and the extracted files. Hosted tests verify this through the sealed executable
and verify removal. The [Windows acquisition rehearsal](../release/portable-windows/bootstrap/README.md)
records the host policy result. Windows remains gated pending clean desktop checks.

Run the same tool with `uninstall` to remove the installation offline. Supply the same
`-install-dir PARENT` for a custom installation. Stop
GridGrind processes first. Uninstall verifies the owned inventory and leaves caller files in the
parent and workspace alone. If removal is interrupted, run the same command again to resume.
Unexpected entries, changes to owned bytes, alternate data streams, and files held open can cause a refusal. Desktop
acquisition policy and the complete workbook qualification matrix remain release requirements.

Build the native console launcher from `./cmd/gridgrind` in the same Go module and place it at
`bin/gridgrind.exe`. It runs the private `runtime/bin/java.exe` with `lib/gridgrind.jar` and
forwards console arguments and streams. The hosted workbook trial installs a JAR built from the
tested revision with a pinned candidate runtime. It exercises request-owned workbook reads, fresh
saves, occupied-target refusal, and replacement on local NTFS through the installed command.
Use the exact stored name of each path component on a fixed NTFS drive. The trial refuses junctions,
other reparse points, case-sensitive directories, short-name aliases, and alternate data streams.
For named-module hosts, NTFS workbook file operations require native access for the engine module.
Publication flushes the file through its write-capable handle. Directory durability remains unestablished.

Run `go test -count=1 -v` in [the Windows probe module](../release/windows-probes) on native Windows x64 and ARM64, with the temporary directory on local NTFS. Retain the complete output and the Windows build and policy state. The probes check the handle API and its behavior independently of GridGrind. Workbook entry binding, refusal ordering, durability and desktop acquisition also need application and policy qualification on both Windows architectures.

### Windows desktop qualification kit

Build on a native Windows toolchain host using the pinned [OpenJDK recipe](../scripts/rehearse-windows-openjdk.sh)
and the same retained GridGrind JAR for each architecture. Keep the clean desktop separate from
the build host. From the repository root in PowerShell, set `$BuildRoot` to the recipe's
`gridgrind-openjdk` directory, `$RetainedJar` to the absolute directory containing
`gridgrind.jar` and its `SHA256SUMS`, and `$Kit` to a new absolute directory outside the
checkout. Use a private local fixed NTFS scratch directory for `TEMP` and `TMP`.

```powershell
./scripts/stage-windows-openjdk-runtime.ps1 -BuildRoot $BuildRoot
python -B -m release_tooling.qualify_windows_workbooks $RetainedJar --openjdk-build $BuildRoot --desktop-kit $Kit
if ($LASTEXITCODE -ne 0) { throw 'Windows desktop kit preparation failed.' }
```

Record the printed manifest digest through a separate trusted channel. The kit contains the tested
ZIP, its matching sealed installer, their SHA-256 checksums, and `desktop-kit.json` with the exact
packager commit, JAR and runtime digests. The manifest records pending desktop checks.
Repeat for x64 and ARM64, and review the two manifest digests, commit, version, and JAR digest
before putting the four assets on a private HTTPS test endpoint. Use the
[acquisition rehearsal](../release/portable-windows/bootstrap/README.md#private-desktop-trial)
to test both the PowerShell and browser routes with the same bytes.

Collect the following evidence separately on native Windows 11 25H2 x64 and ARM64 workstations before completing the port.

- Record the OS build and machine and process architectures. With the default policy and a standard user account, exercise the interactive PowerShell and browser acquisition routes for the unsigned helper and launcher. On a clean client without the v14 prerequisite, verify refusal before any GridGrind install state. After provisioning the prerequisite, repeat installation, launch and offline removal. Check removal again after the prerequisite is taken away. Record exact package hashes, the Mark-of-the-Web from acquisition through execution, and any Smart App Control refusal. Check the managed restrictive-policy route separately.
- On local NTFS, measure held-handle relative opens and stored-name binding, reparse and hardlink behavior, no-replace file and directory publication, and write-capable flushes. Test alternate data streams, case-sensitive directories and short-name aliases at the file authority boundary. Preserve collision, sharing refusal, interrupted cleanup and ambiguous result witnesses. Exercise strict ZIP validation and extraction on the two native workstations.
- With the exact Java 27 runtime, exercise the installed launcher and retained JAR, the named module and an embedding application as separate entry points. Record effective native-access and final-field options, granted modules, denial outcomes, process and PE architecture, and workbook behavior. Verify both launcher variants preserve console arguments, I/O, exit status, cancellation and handle inheritance.
- For the selected Windows runtime, tie each x64 and ARM64 image to its exact full source tree and matching build and redistribution materials. Record immutable revisions, archive hashes, toolchain and build configuration provenance, and notices for all included components.
