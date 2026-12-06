# Generate and rehearse the Windows bootstrap

Use a reviewed candidate containing the Windows x64 and ARM64 installers, their ZIP packages
and `SHA256SUMS`. Verify the checksum file against its digest from the trusted candidate
record. Run the renderer on a POSIX host from the repository root.

```sh
python3 -B -m release_tooling.portable_windows_bootstrap --version "$version" --assets "$assets" \
  --checksums-sha256 "$checksum_digest" > install-gridgrind-windows.ps1
```

The renderer measures the four assets, verifies the installer PE architectures and binds
the resulting script to the fixed release tag. The release producer verifies the complete
package and retains the installer and native qualification evidence. The online bootstrap
requires the exact assets at its pinned URLs.

Add `--paste` for an interactive Windows PowerShell 5.1 block that leaves the prompt open and
preserves the installer exit code in `$LASTEXITCODE`. Add `--paste --uninstall` for the
interactive uninstall block. The saved script uses the grammar in the
[portable install guide](../../../docs/PORTABLE_INSTALL.md). Online uninstall downloads only
the matching installer.

The bootstrap selects the native machine reported by `IsWow64Process2`, including from an
emulated x64 process on ARM64. It downloads to a protected NTFS directory with a strict
size bound. It verifies the SHA-256 before and after Windows Attachment Services acts on
the file, then passes that file to Windows Shell execution with zone checks enabled.
The host's script execution and attachment policies determine whether it can run.
Constrained Language Mode can block the bootstrap's `Add-Type` interop.

The hosted workflow exercises download bounds, digest and collision refusals, native
architecture, protected staging and the attachment policy response for a locally built
unsigned installer. Its runners are Windows Server x64 and Windows 11 ARM64. The desktop
plan covers clean 25H2 x64 and ARM64 workstations, browser acquisition, SmartScreen, Smart App
Control and managed PowerShell policy.
[Hosted workflow](../../../.github/workflows/windows-acquisition.yml) · [Desktop qualification plan](https://github.com/resoltico/GridGrind/issues/280)

## Rehearsal inputs

Use the [desktop qualification kits](../../../docs/PORTABLE_BUILD.md#windows-desktop-qualification-kit)
and the authorized download origin defined in the desktop issue. Compare each kit manifest
digest with the separately recorded value, then verify the four assets against their manifests.
Combine the verified checksum lines in the rehearsal directory's `SHA256SUMS`.

For an authorized rehearsal origin, add `--rehearsal-url "$https_directory"` to the
renderer command and supply the trusted SHA-256 of the combined checksums. The renderer
binds the same lengths and hashes to the rehearsal origin and uses the same Windows
attachment checks and Shell launch. Record the observed origin, zone marks, policy prompts,
installer result, launcher result and uninstall result as specified in the desktop plan.
