# Install GridGrind on Apple Silicon

A matching archive and installer are required. Obtain both from a source you trust. The installer verifies that the local archive matches its embedded size and SHA-256. A party that supplies both files can substitute the pair. The first release with this install route is `0.79.0`. Use the archive and installer from the same GitHub release. Hosted release preparation qualifies the macOS 15 ARM64 baseline.

## Download and verify

On an Apple Silicon Mac, fetch the files for the exact release from a trusted location. The
qualified route uses command-line HTTPS acquisition and a saved installer. Browser quarantine
and managed-device policy can change whether a saved script or the bundled runtime can run.
Keep system protections enabled. If a managed policy blocks the command, ask its administrator.

```sh
version=0.79.0
base="https://github.com/resoltico/GridGrind/releases/download/v$version"
installer=install-gridgrind-macos-arm64.sh
archive="gridgrind-$version-macos-arm64.tar.gz"
curl --proto '=https' --proto-redir '=https' -fL -O "$base/$installer" &&
curl --proto '=https' --proto-redir '=https' -fL -O "$base/$archive" &&
curl --proto '=https' --proto-redir '=https' -fL -O "$base/SHA256SUMS" &&
awk -v installer="$installer" -v archive="$archive" '$2 == installer || $2 == archive { print; seen[$2]++ } END { if (seen[installer] != 1 || seen[archive] != 1) exit 1 }' SHA256SUMS > portable.SHA256SUMS &&
shasum -a 256 -c portable.SHA256SUMS
```

Run the saved installer only after both checksum entries pass. Preserve the installer for
later offline removal.

## Run and install

The archive contains GridGrind and its private Eclipse Temurin Java 27 JRE. To run from an extracted archive, invoke `gridgrind-<version>/bin/gridgrind` by its path. Keep the whole directory together when moving it.

The default installation directory is `$HOME/.local/bin`. The current installer checks your home directory and creates missing default components after verifying the archive. The published `0.79.0` installer requires the default directory to exist. Run the saved installer with `/bin/sh` and the matching local archive. The saved script can have ordinary read permissions.

```sh
mkdir -p "$HOME/.local/bin"
version=0.79.0
/bin/sh ./install-gridgrind-macos-arm64.sh --archive "./gridgrind-$version-macos-arm64.tar.gz"
```

Substitute the matching version in the archive filename. Use `--install-dir '/absolute/path/to/bin'` for an existing custom directory and use that same directory for updates and removal. The installer prints the absolute command path. Use that path directly or put its directory first in your shell's PATH. The installer leaves shell profiles alone. `/bin/sh ./install-gridgrind-macos-arm64.sh --help` describes the accepted modes.

Run the installer from a native Apple Silicon shell on local APFS. Use the complete physical spelling of the installation directory, including its case. Every component must be a real directory on local APFS with ownership enforcement. Each ancestor must be owned by your account or root. An ancestor writable by group or others must have the sticky bit and no ACL grants. Ancestors may have deny-only ACLs. The bin directory must be owned by your account, with no group or other write bits and no extended ACL. The archive input must be an ordinary local APFS file. This candidate uses macOS system Perl and utilities for installation and removal. The release floor is macOS 15 on Apple Silicon. Intel Macs are outside this install route.

Choose a bin outside GridGrind's private state. Both installer modes reserve the path components `.gridgrind-install`, `.gridgrind-install-removal`, `.gridgrind-install.lock` and names beginning with `.gridgrind-stage-`, including case aliases. This keeps an installation from writing into another generation, journal or staging directory.

The launcher uses the private Java executable, preserves the working directory and forwards the user arguments, streams and process status. `JDK_JAVA_OPTIONS`, `JAVA_TOOL_OPTIONS` and `_JAVA_OPTIONS` can affect the private JVM as they do with a direct Java invocation. Keep the vendor bundle intact, including its signature and legal files.

## Update and remove

Run the installer that matches the archive you want to activate. An explicit downgrade uses the same process. Reinstalling identical bytes reuses the verified generation. The installer refuses different bytes for the same version in a given bin. Every installed generation stays on disk until uninstall so a launcher that resolved its generation before an update can still start. Allow about 233 MiB of installed space for each generation, plus staging space during installation. A single removal journal is limited to 64 MiB. Install refuses an addition that would put removal over that limit.

Finish GridGrind jobs before removing the installation. Keep a saved installer that supports the installation's receipt schema. Its archive can be deleted before removal.

```sh
/bin/sh ./install-gridgrind-macos-arm64.sh --uninstall
```

Removal uses the verified inventory to unlink owned entries. Foreign or changed entries cause a refusal. If removal was interrupted after its journal appeared, run `--uninstall` again in the same bin. Restore any changed owned bytes or move foreign objects out of the installation yourself after inspecting the refusal. Keep the journal until removal completes. The bin directory and user files remain available.

If you reproduced a nested installation with an earlier local candidate in a disposable tree, use the exact saved installer that created the inner installation to uninstall it offline before retrying the outer operation. Finish jobs from both installations first. Use the rebuilt installer for the outer bin after the inner removal succeeds. If the earlier installer refuses ownership or you cannot verify which script created the fixture, keep the state for inspection.

A killed installer can leave an empty `.gridgrind-install.lock` directory. First establish that no install or uninstall is running against that bin, including from another shell or automation. Remove only the reported empty lock with `rmdir '/absolute/path/to/bin/.gridgrind-install.lock'`, then retry the intended operation. An installation interrupted before activation may contain a verified inactive generation that can be reused or uninstalled. Interrupted staging directories are outside the installed inventory. If namespace checks fail during an operation, the installer may leave its lock and staging in place. Restore a qualified physical path and inspect those remnants before cleanup. The lifecycle assumes a stable local directory and cooperating installers. Process interruption recovery does not cover power loss or concurrent uninstall with running or about-to-launch commands.
