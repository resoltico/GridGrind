#!/usr/bin/env bash
# Build the legacy JRE from pinned source on the current Windows runner.
set -euo pipefail

source_commit=03d8fb0da157ce832839b05c99f2c9f78de25cb8
source_sha256=f6bcb4557ba40419843e794f5504fc2f8fc4f8ddd5ed3f67a21f6d21abb8037b
source_url="https://codeload.github.com/openjdk/jdk27u/tar.gz/$source_commit"
# OpenJDK 27u's jlink determinism fix ships in 27.0.2. Retire this patch after
# unchanged-image relinks agree on the replacement source: https://github.com/resoltico/GridGrind/issues/266
patch_sha256=09a52e8ccfe9c3c532ba17c513087c9d7bbdd2a8d10c05cfbc69e66e25aedc9a
repo_root=$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd)
case "${EXPECTED_ARCH:?}" in
    X64)
        boot_url=https://download.java.net/java/GA/jdk26/c3cc523845074aa0af4f5e1e1ed4151d/35/GPL/openjdk-26_windows-x64_bin.zip
        boot_sha256=2dd2d92c9374cd49a120fe9d916732840bf6bb9f0e0cc29794917a3c08b99c5f
        vs_component=Microsoft.VisualStudio.Component.VC.Tools.x86.x64
        compiler_arch=x64
        openjdk_cpu=x86_64
        ;;
    ARM64)
        boot_url=https://github.com/adoptium/temurin26-binaries/releases/download/jdk-26%2B35-ea-beta/OpenJDK26U-jdk_aarch64_windows_hotspot_26_35-ea.zip
        boot_sha256=4892cd9714e222947de1a7415a696f43adf691560522dc5858c0a8af070912c0
        vs_component=Microsoft.VisualStudio.Component.VC.Tools.ARM64
        compiler_arch=arm64
        openjdk_cpu=aarch64
        ;;
    *) printf 'Unsupported Windows runner architecture: %s\n' "$EXPECTED_ARCH" >&2; exit 1 ;;
esac

work="$(cygpath -u "${RUNNER_TEMP:?}")/gridgrind-openjdk"
mkdir "$work"
source_dir="$work/source"
mkdir "$source_dir" "$work/boot"
cd "$work"
source_patch="$work/openjdk-source.patch"
cp -- "$repo_root/release/portable-windows/openjdk-source.patch" "$source_patch"

download() {
    local url=$1 destination=$2 checksum=$3
    curl -q --proto '=https' --proto-redir '=https' --fail --silent --show-error --location \
        --max-time 240 --retry 2 --output "$destination" "$url"
    printf '%s  %s\n' "$checksum" "$destination" | sha256sum --strict --check -
}

printf 'OpenJDK source %s SHA-256 %s\n%s\nBoot JDK SHA-256 %s\n%s\n' \
    "$source_commit" "$source_sha256" "$source_url" "$boot_sha256" "$boot_url"
download "$source_url" source.tar.gz "$source_sha256"
printf 'OpenJDK 27u backport SHA-256 %s\n' "$patch_sha256"
printf '%s  %s\n' "$patch_sha256" "$source_patch" | sha256sum --strict --check -
download "$boot_url" boot.zip "$boot_sha256"
tar --extract --gzip --file source.tar.gz --directory "$source_dir" --strip-components=1
unzip -q boot.zip -d boot
rm -- source.tar.gz boot.zip

shopt -s nullglob
boot_dirs=("$work"/boot/*/)
if [[ ${#boot_dirs[@]} != 1 || ! -f "${boot_dirs[0]}bin/java.exe" ]]; then
    printf '%s\n' 'The boot archive must contain one JDK with a Java launcher.' >&2
    exit 1
fi
boot_dir=${boot_dirs[0]%/}
boot_settings=$("$boot_dir/bin/java.exe" -XshowSettings:properties -version 2>&1)
printf '%s\n' "$boot_settings" | grep -E 'java.runtime.version|os.arch'
printf '%s\n' "$boot_settings" | grep -Eq "^[[:space:]]*os.arch = ${EXPECTED_JAVA_ARCH:?}[[:space:]]*$"
cygpath -aw "$boot_dir" > "$work/boot-path"

uname -a
pacman -Q autoconf bash make tar unzip zip curl
vswhere='/c/Program Files (x86)/Microsoft Visual Studio/Installer/vswhere.exe'
vs_path=$("$vswhere" -latest -products '*' -requires "$vs_component" -property installationPath | tr -d '\r')
vs_version=$("$vswhere" -latest -products '*' -requires "$vs_component" -property installationVersion | tr -d '\r')
case "$vs_version" in
    17.*) vs_year=2022 ;;
    18.*) vs_year=2026 ;;
    *) printf 'A supported native Visual Studio installation was not found: %s\n' "$vs_version" >&2; exit 1 ;;
esac
compilers=("$(cygpath -u "$vs_path")"/VC/Tools/MSVC/14.44.*/bin/Host"$compiler_arch"/"$compiler_arch"/cl.exe)
if [[ ${#compilers[@]} == 0 ]]; then
    printf 'Visual Studio %s lacks the native MSVC 14.44 compiler for %s.\n' "$vs_version" "$compiler_arch" >&2
    exit 1
fi
printf 'Visual Studio %s at %s\nNative MSVC candidates:\n' "$vs_version" "$vs_path"
printf '%s\n' "${compilers[@]}"

cd "$source_dir"
git_exe='/c/Program Files/Git/bin/git.exe'
"$git_exe" apply --check < "$source_patch"
"$git_exe" apply < "$source_patch"
# A source archive has no .git directory. OpenJDK's trailing + denotes modified source.
printf '.:git:%s+\n' "$source_commit" > "$work/expected-source"
cp "$work/expected-source" .src-rev
# Fix OpenJDK's build date to the upstream release date at midnight UTC.
export SOURCE_DATE_EPOCH=1794873600
# An x64 MSYS2 shell on Windows ARM64 can report x64 even on a native ARM64 runner.
platform="$openjdk_cpu-pc-cygwin"
if ! bash configure --with-conf-name=gridgrind \
    --build="$platform" --openjdk-target="$platform" \
    --with-boot-jdk="$boot_dir" \
    --with-toolchain-version="$vs_year" --with-msvc-toolset-version=14.44 \
    --without-version-pre --with-version-build=4 --with-version-opt=gridgrind-rehearsal \
    --with-native-debug-symbols=none --with-jobs=2 \
    --disable-warnings-as-errors; then
    if [[ -f config.log ]]; then
        grep -n -E -C 12 'checking whether the C compiler works|fatal error|LINK :' config.log || :
    fi
    exit 1
fi
spec=build/gridgrind/spec.gmk
for role in BUILD TARGET; do
    if ! grep -Eq "^OPENJDK_${role}_CPU[[:space:]]*:=[[:space:]]*${openjdk_cpu}[[:space:]]*$" "$spec"; then
        printf 'OpenJDK configure did not select the expected %s CPU %s.\n' "$role" "$openjdk_cpu" >&2
        exit 1
    fi
done
if ! grep -Eq '^CC_VERSION_NUMBER[[:space:]]*:=[[:space:]]*19[.]44([.]|$)' "$spec"; then
    printf '%s\n' 'OpenJDK configure did not select the expected MSVC 14.44 toolset.' >&2
    exit 1
fi
sed -n -E 's/^CC_VERSION_NUMBER[[:space:]]*:=[[:space:]]*19\.([0-9.]+)[[:space:]]*$/14.\1/p' "$spec" > "$work/msvc-minimum"
test -s "$work/msvc-minimum"
grep -E '^(OPENJDK_(BUILD|TARGET)_(OS|CPU)|TOOLCHAIN_(TYPE|VERSION)|CC_VERSION_NUMBER|SYSROOT_CFLAGS|MSVCR_DLL|MSVCP_DLL|VCRUNTIME_1_DLL|UCRT_DLL_DIR)[[:space:]]*[:?]?=' "$spec"
# OpenJDK java.base copies these configured Microsoft DLLs into the Windows image.
configured_path() {
    sed -n -E "s/^${1}[[:space:]]*:=[[:space:]]*//p" "$spec"
}

record_dll() {
    local role=$1 path=$2 windows_path measurement
    windows_path=$(cygpath -aw "$path")
    measurement=$(sha256sum -- "$path")
    printf '%s\t%s\t%s\t%s\n' "$role" "${path##*/}" "$windows_path" "${measurement%% *}"
}

{
    printf 'role\tname\tpath\tsha256\n'
    for role in MSVCR_DLL MSVCP_DLL VCRUNTIME_1_DLL; do
        dll=$(configured_path "$role")
        if [[ -n "$dll" ]]; then record_dll "$role" "$dll"; fi
    done
    ucrt=$(configured_path UCRT_DLL_DIR)
    if [[ -n "$ucrt" ]]; then
        for dll in "$ucrt"/*.dll; do record_dll UCRT_DLL_DIR "$dll"; done
    fi
} > "$work/windows-runtime-inputs.tsv"
if ! make LOG=warn legacy-jre-image > "$work/make.log" 2>&1; then
    tail -n 120 "$work/make.log"
    exit 1
fi
tail -n 40 "$work/make.log"

# Re-run the same native jlink recipe against the existing JMODs and release file.
# The pre-marker makes OpenJDK remove the old image before linking. Its -only
# target skips compilation dependencies, leaving the link inputs unchanged.
jre=build/gridgrind/images/jre
jlink=build/gridgrind/support/images/jre/_jlink_jre
original=$(sha256sum -- "$jre/lib/modules")
printf 'Initial legacy JRE module image SHA-256 %s\n' "${original%% *}"
rm -- "${jlink}_pre.marker" "${jlink}_exec.marker"
if ! timeout 5m make LOG=warn legacy-jre-image-only > "$work/relink.log" 2>&1; then
    tail -n 120 "$work/relink.log"
    exit 1
fi
test -f "${jlink}_pre.marker" && test -f "${jlink}_exec.marker" || {
    printf '%s\n' 'OpenJDK did not run the legacy JRE link recipe again.' >&2
    exit 1
}
relinked=$(sha256sum -- "$jre/lib/modules")
printf 'Repeated legacy JRE module image SHA-256 %s\n' "${relinked%% *}"
if [[ "$original" != "$relinked" ]]; then
    printf '%s\n' 'The same native OpenJDK link inputs produced a different module image.' >&2
    exit 1
fi

mv "$jre" "$work/runtime"
cp -- "$source_patch" "$work/runtime/${source_patch##*/}"
