# Install GridGrind

GridGrind's portable archives include the Java runtime. Use the installer and archive for the
same version and native architecture from a trusted source. The installer checks the archive's
length and SHA-256 against its embedded values. Keep the matching installer for offline removal.

| Platform | Target | Package |
| --- | --- | --- |
| Apple Silicon macOS 15 or later | `macos-arm64` | `gridgrind-<version>-macos-arm64.tar.gz` |
| Native Linux x64 | `linux-x64` | `gridgrind-<version>-linux-x64.tar.gz` |
| Native Linux ARM64 | `linux-arm64` | `gridgrind-<version>-linux-arm64.tar.gz` |
| Native Windows x64 | `windows-x64` | `gridgrind-<version>-windows-x64.zip` |
| Native Windows ARM64 | `windows-arm64` | `gridgrind-<version>-windows-arm64.zip` |

Choose a [published release](https://github.com/resoltico/GridGrind/releases) that carries the
files for your target. The following macOS and Linux commands use the executable installer
`install-gridgrind-<target>`. To install the published v0.79.0 macOS package, follow its
[original installation guide](https://github.com/resoltico/GridGrind/blob/v0.79.0/docs/PORTABLE_MACOS.md).
On Windows, the zip and `bin\gridgrind.cmd` route in the [quick start](QUICK_START.md) works
without running an unsigned installer. The installer is an alternative; Windows App Control
may block unsigned executable files.

## macOS and Linux

Download from the command line on macOS. A browser can quarantine the unnotarized installer,
which Gatekeeper may then block. Follow your system's execution policy.
[Signing and notarization](https://github.com/resoltico/GridGrind/issues/281) are tracked separately.

In a new download directory, set the version and target. The commands verify the two matching
entries in the fixed release's `SHA256SUMS` before running the installer.

```sh
version='<published-version>'
target=macos-arm64
base="https://github.com/resoltico/GridGrind/releases/download/v$version"
installer="install-gridgrind-$target"
archive="gridgrind-$version-$target.tar.gz"
curl -q --proto '=https' --proto-redir '=https' -fL -O "$base/$installer" &&
curl -q --proto '=https' --proto-redir '=https' -fL -O "$base/$archive" &&
curl -q --proto '=https' --proto-redir '=https' -fL -O "$base/SHA256SUMS" &&
awk -v a="$archive" -v i="$installer" '
  $2 == a || $2 == i { print; count[$2]++ }
  END { if (count[a] != 1 || count[i] != 1) exit 1 }
' SHA256SUMS > portable.SHA256SUMS &&
case "$target" in
  macos-arm64) shasum -a 256 -c portable.SHA256SUMS ;;
  linux-x64|linux-arm64) sha256sum -c portable.SHA256SUMS ;;
  *) printf "%s\n" "Choose a macOS or Linux target." >&2; false ;;
esac &&
chmod u+x "./$installer" &&
"./$installer" install --archive "./$archive"
```

The installer puts the data under `${XDG_DATA_HOME:-$HOME/.local/share}/gridgrind` and creates
the `gridgrind` symlink under `${XDG_BIN_HOME:-$HOME/.local/bin}`. The installer ignores relative
values in the XDG variables and uses the corresponding default. It prints a line to put its bin
first when `PATH` cannot find `gridgrind` or finds a different executable first, including on a
successful reinstall or retry. Add that line
after other `PATH` changes in the startup file for how you start your shell.

- For interactive non-login Bash, use `~/.bashrc`. For login Bash, use the first readable file
  among `~/.bash_profile`, `~/.bash_login` and `~/.profile`. Create `~/.profile` if none exists.
  Add the line only if the login file does not already load it.
- For interactive zsh, including login terminals, use `~/.zshrc`. For non-interactive login
  zsh, use `~/.zprofile`. If you set `ZDOTDIR`, use the corresponding file in that directory.
- For fish, use `~/.config/fish/config.fish` or `fish/config.fish` under an absolute
  `XDG_CONFIG_HOME`. The supplied line moves the bin to the front of `PATH`.

Start a fresh shell in that mode and run `gridgrind version`. You can also use the absolute path
printed by the installer. The installer leaves shell profiles alone. Native Linux qualification
uses Ubuntu 26.04.

Before materializing recipes on Linux or macOS, select a locale that gives Java a UTF-8 native
filename encoding. Run `locale charmap` in the same shell to check for `UTF-8`. On Ubuntu 26.04,
`export LC_ALL=C.UTF-8` selects such a locale. See the [CLI filename requirements](CLI.md).

### Upgrade from v0.79.0 on macOS

The installer refuses v0.79.0 state under `~/.local/bin/.gridgrind-install` or the corresponding
custom bin directory. It reports the location. Use the original
[`install-gridgrind-macos-arm64.sh` from v0.79.0](https://github.com/resoltico/GridGrind/releases/tag/v0.79.0)
to remove that installation first.

```sh
/bin/sh ./install-gridgrind-macos-arm64.sh --uninstall
```

If you installed into a custom bin, pass the old script the same `--install-dir` value used for
that installation. Once removal succeeds, install with the executable and archive from the
version you want. Earlier qualification layouts also have to be removed with the installer
that created them.

## Windows qualification

Use the matching `install-gridgrind-<target>.exe` and ZIP from a
[verified desktop kit](https://github.com/resoltico/GridGrind/issues/280). Verify the files
against the kit's measured checksums. Installing and launching require the native Microsoft
Visual C++ v14 Redistributable. The installer reports the minimum version if the system runtime
needs an update. Ask your administrator if you cannot install the runtime yourself.

From PowerShell in the verified download directory, choose the kit architecture and version.

```powershell
$Target = 'windows-arm64'
$Version = '<kit-version>'
$Installer = Join-Path (Get-Location) "install-gridgrind-$Target.exe"
& $Installer install --archive ".\gridgrind-$Version-$Target.zip"
```

The default data directory is `%LOCALAPPDATA%\Programs\GridGrind`. The command is
`bin\gridgrind.exe` inside it. The installer adds the bin directory to the current user's
`PATH` if needed. Open a new terminal and run `gridgrind version`. A verified ZIP with
Mark-of-the-Web is accepted. Its mark is preserved on executable material, and Windows policy
can deny launching the installer or installed command.
The launcher refuses an installation path that would change when converted to the active
Windows ANSI code page, because the bundled Java cannot start from it. Arguments keep their
full Unicode text. GridGrind refuses an argument only when it cannot tell which text you
typed, for example when a wildcard such as `*` sits beside text outside that code page.

## Run without installing

Extract the complete package into a directory your account owns. On macOS or Linux, call
`gridgrind-<version>/bin/gridgrind` by its path. On Windows, call
`gridgrind-<version>\bin\gridgrind.exe`. Keep the runtime and JAR in the extracted directory
together with the launcher.

Windows with Smart App Control enforced blocks the unsigned `gridgrind.exe` and installer.
On such a PC, extract the package and call `bin\gridgrind.cmd` instead, by its path or by
adding the bin directory to your `PATH`. Type the `.cmd` extension, because Windows prefers
`gridgrind.exe` for a bare `gridgrind`. The script starts the bundled Java, which BellSoft
signs, with the GridGrind JAR. Running it is your decision about that PC's policy.

`cmd.exe` reads the script's arguments as a command line, so quote any path that contains
`&`, `|`, `<`, `>`, `^` or `%`. PowerShell does not add those quotes for you. Scripts and
agents should instead call the bundled Java directly, which passes every argument as typed:

```powershell
& "$Home\gridgrind-<version>\runtime\bin\java.exe" -jar "$Home\gridgrind-<version>\lib\gridgrind.jar" version
```

Extract the package to a folder whose path uses only characters of your Windows ANSI code
page, such as `C:\GridGrind`. The bundled Java cannot start from other folders, which can
include folders under a user profile whose name uses other characters.

## Update and remove

Run the installer with `--help` or `-h` for usage, or with `--version` to print
the embedded GridGrind version and target. Use each flag on its own.

To update in place from the immediately preceding published release for your target, run the
installer for the desired version with its matching archive. If you skip releases, update one
release at a time or uninstall with the installer that created the installation before installing
the desired version. The standalone installer refuses the v0.79.0 layout and state from
earlier unpublished candidates that lack the supported installation record format. Follow the
refusal's removal or update instructions. Installation keeps the active and previous versions.
On Windows, pruning reports older versions held open by a process and retries on a later
operation. Reinstalling the same active archive reports that GridGrind is already installed.
An archive with different bytes cannot replace a recorded version.

Use `--data-dir DIR` and `--bin-dir DIR` on install to choose custom locations. Both flags
require absolute physical paths that your account owns and other accounts cannot modify.
Spell out the intended directory without parent components (`..`). If a component is a symbolic
link or Windows reparse point, use its physical path. Repeat any custom location flags when
updating. For uninstall, pass the custom data directory. The installer reads the bin directory
from the installation record.

On Windows, an access-control refusal names the account identifier, account name when available,
affected path, and remedy. A missing or unreadable archive is reported before location checks.
Install, update and uninstall share one lock per Windows account. Wait for another installer
operation to finish even if it uses different directories. GridGrind workbook paths on Windows
must use case-insensitive NTFS directories. If a workbook path traverses a case-sensitive NTFS
directory, including a parent, GridGrind refuses the path with `UNSAFE_PATH_ACCESS`.

For a first install, GridGrind prepares its ownership record in the data parent. If that parent
is read-only or on another filesystem, it can use the protected command directory. At least one
location must be writable and support atomic rename into the data directory. If neither works,
choose a writable child directory on the desired volume as `--data-dir`, with a writable data
parent on that volume. A hard stop before the first record can leave a private
`.gridgrind-bootstrap-*` directory at the chosen location.

Finish GridGrind jobs before removing the installation. Uninstall uses the saved installer
without the archive or Java, and Windows removal needs no VC++ runtime. Run `"./$installer" uninstall` on macOS or Linux, or
`& $Installer uninstall` in Windows PowerShell. On Windows, removal also removes the `PATH`
entry the installer added and preserves the other entries, registry value type and
trailing terminators. If the installer cannot edit the current Windows user PATH without
losing information, installation can complete with manual PATH instructions.
Uninstall removes the empty data directory if the installer created it. Shared bin directories
are kept. Windows also removes an empty, installer-created bin directory inside the data directory.
Windows retries sharing violations, pending deletions and Windows cannot-delete errors for up to
five seconds per entry. If an entry stays blocked, close any program using the reported path and
run the same uninstall command again.

- `GridGrind was removed.` reports completed removal.
- `GridGrind is not installed.` reports that no installation was found at the selected location.
- `GridGrind removal resumed and completed.` reports completed recovery after interruption.
- `GridGrind operation refused` is followed by the reason. Keep the recorded state and resolve the reported problem before retrying.

If an interruption leaves scratch files whose ownership the installer cannot verify, it
preserves them and reports the path. Inspect the reported contents, move them aside, and
retry. The active installation remains usable.

See the [distribution threat model](DISTRIBUTION_THREAT_MODEL.md) for the installer's ownership
and recovery rules.
