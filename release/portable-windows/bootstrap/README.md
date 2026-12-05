# Windows acquisition rehearsal

Render the acquisition command from a reviewed candidate containing the Windows x64 and ARM64
installers, their ZIP packages, and `SHA256SUMS`. Obtain the checksum file's digest from the
trusted candidate record. Run the renderer on a POSIX release host from the repository root.

```sh
python3 scripts/portable_windows_bootstrap.py --version "$version" --assets "$assets" \
  --checksums-sha256 "$checksum_digest" > install-gridgrind-windows.ps1
```

Add `--paste` to render an interactive Windows PowerShell 5.1 block that leaves the prompt
open and retains the installer exit code in `$LASTEXITCODE`. Add `--paste --uninstall` to
render the uninstall block. The saved script supports `-Uninstall`, `-Archive` for a verified
local ZIP, and `-InstallDir`. Its online uninstall downloads only the matching installer.
The saved script is subject to the host's script execution policy.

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
