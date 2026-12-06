# Windows acquisition rehearsal

Render the acquisition command from a reviewed candidate containing the Windows x64 and ARM64
installers, their ZIP packages, and `SHA256SUMS`. Obtain the checksum file's digest from the
trusted candidate record. Run the renderer on a POSIX release host from the repository root.

```sh
python3 -m release_tooling.portable_windows_bootstrap --version "$version" --assets "$assets" \
  --checksums-sha256 "$checksum_digest" > install-gridgrind-windows.ps1
```

Add `--paste` to render an interactive Windows PowerShell 5.1 block that leaves the prompt
open and retains the installer exit code in `$LASTEXITCODE`. Add `--paste --uninstall` to
render the uninstall block. The saved script accepts `install` and `uninstall`, with
`--data-dir DIR` and `--bin-dir DIR` for custom locations. Install accepts `--archive FILE`
to use a saved ZIP. Online uninstall downloads only the installer.

The saved script follows the host's execution policy. The bootstrap uses `Add-Type` for
native architecture detection and Windows attachment and Shell checks. Constrained Language
Mode can block `Add-Type`. Managed desktops require separate qualification.

The renderer binds all four Windows asset names to the fixed release tag and measures the
bytes against the trusted inventory. It checks the helper's PE architecture. The release
producer remains responsible for complete package, installer binding, and qualification
evidence. The generated online route assumes those pinned assets have been published.

The script selects the native machine reported by `IsWow64Process2`, including from an
emulated x64 process on ARM64. It downloads into a protected NTFS directory with a strict byte
limit and checks SHA-256 before applying Windows Attachment Services. The script rechecks the
saved file after attachment checks and asks the Windows Shell to run that same file with its own
zone checks enabled. A policy refusal stops acquisition.

The hosted rehearsal checks a bounded HTTPS download of a pinned small file, synthetic transfer
failures, native architecture, private NTFS staging, and the hosted attachment policy response
for a locally built unsigned helper. It exercises Windows Server on x64 and Windows 11 on
ARM64. It does not publish an installer, establish the browser acquisition behavior, or replace
clean Windows 11 x64 desktop or managed client policy evidence. An emulated x64 PowerShell
process on Windows on Arm is a distinct case and must be recorded when exercised.


## Private desktop trial

Use the [desktop qualification kits](../../../docs/PORTABLE_BUILD.md#windows-desktop-qualification-kit)
for both architectures. Verify each manifest against the digest captured on the build host, then verify
the four assets against the manifest measurements. Put the four files in one local directory and combine
the two verified kits’ checksum lines into its `SHA256SUMS`. Put the same four files on a private
HTTPS endpoint with a certificate trusted by the clean desktop and a URL it can reach without embedded
credentials or query tokens.

Add `--rehearsal-url "$private_https_directory" --paste` to the renderer command above. Verify
its expected checksum-file digest from the reviewed local directory. The private URL changes the
download origin. The renderer uses the same length, SHA-256, attachment checks and Shell launch. Exercise the saved script or the pasted block in stock Windows PowerShell, and separately
download the installer and ZIP through the browser from the same origin. On each route record the
actual origin, marks, policy prompts, installer result, launcher result and uninstall result. A policy
refusal is evidence for that host and policy.
