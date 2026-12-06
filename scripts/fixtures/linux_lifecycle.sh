#!/bin/sh
# Run inside the network-disabled native Ubuntu fixture as an unprivileged user.
set -eux
[ "$#" -eq 5 ]
archive=/native/assets/$1
installer=/native/assets/$2
version=$3
case $4 in
    x86_64) java_arch=amd64 ;;
    aarch64) java_arch=aarch64 ;;
    *) exit 2 ;;
esac
jar_sha=$5
bin=$HOME/.local/bin
launcher=$bin/gridgrind
root=$HOME/.local/share/gridgrind
unset XDG_DATA_HOME XDG_BIN_HOME
export PATH=/usr/bin:/bin
export TMPDIR="$HOME"
[ "$(id -u)" -eq 65534 ]
if command -v java; then
    printf '%s\n' 'The stock qualification guest must have no Java on PATH.' >&2
    exit 1
fi

workspace='/native/workspace/run with spaces'
mkdir "$workspace"
cd "$workspace"
printf '%s\n' 'caller data' > caller.marker
"$installer" install --archive "$archive"
test -L "$launcher"
test -L "$root/active"
selector=$(readlink "$launcher")
inode=$(stat -c '%d:%i' "$launcher")
activation_inode=$(stat -c '%d:%i' "$root/active")
archive_sha=$(sha256sum "$archive" | cut -d ' ' -f1)
generation=$root/generations/$version-$archive_sha
test "$(readlink -f "$launcher")" = "$generation/bin/gridgrind"
test "$(readlink -f "$root/active")" = "$generation"
java=$generation/runtime/bin/java
test "$(sha256sum "$generation/lib/gridgrind.jar" | cut -d ' ' -f1)" = "$jar_sha"
printf '%s\n' 'GridGrind native lifecycle verified: install'

PATH="$bin:$PATH"
test "$(command -v gridgrind)" = "$launcher"
JDK_JAVA_OPTIONS=-XshowSettings:properties gridgrind version --format structured >path.stdout 2>jvm.stderr
grep -F "java.home = $generation/runtime" jvm.stderr
grep -F "user.dir = $workspace" jvm.stderr
grep -F "os.arch = $java_arch" jvm.stderr
"$launcher" version --format structured >absolute.stdout 2>absolute.stderr
"$java" -jar /native/assets/reference.jar version --format structured >direct.stdout 2>direct.stderr
grep -F "\"version\":\"$version\"" direct.stdout
cmp direct.stdout path.stdout
cmp direct.stdout absolute.stdout
cmp direct.stderr absolute.stderr

# Exercise ordinary pipe forwarding and a nonzero application exit in the same cwd.
printf '%s' '{invalid fixture' > invalid-request
installed_status=0
gridgrind doctor --request - --execution-root "$workspace" \
    <invalid-request >installed-invalid.stdout 2>installed-invalid.stderr || installed_status=$?
direct_status=0
"$java" -jar /native/assets/reference.jar doctor --request - --execution-root "$workspace" \
    <invalid-request >direct-invalid.stdout 2>direct-invalid.stderr || direct_status=$?
test "$installed_status" -ne 0
test "$installed_status" -eq "$direct_status"
cmp direct-invalid.stdout installed-invalid.stdout
cmp direct-invalid.stderr installed-invalid.stderr
cat installed-invalid.stdout installed-invalid.stderr
printf '%s\n' 'GridGrind native lifecycle verified: launch-and-streams'

"$installer" install --archive "$archive"
test "$(readlink "$launcher")" = "$selector"
test "$(stat -c '%d:%i' "$launcher")" = "$inode"
test "$(stat -c '%d:%i' "$root/active")" = "$activation_inode"
test "$(find "$root/generations" -mindepth 1 -maxdepth 1 -type d | wc -l)" -eq 1
printf '%s\n' 'GridGrind native lifecycle verified: identical-generation'

# An unsupported installation marker beside the command must be refused and preserved.
legacy=$bin/.gridgrind-install
mkdir -m 700 "$legacy"
printf '%s\n' 'previous layout witness' > "$legacy/marker"
if "$installer" uninstall >legacy.stdout 2>legacy.stderr; then
    exit 1
fi
grep -F "$legacy" legacy.stderr
test "$(stat -c '%d:%i' "$launcher")" = "$inode"
test "$(stat -c '%d:%i' "$root/active")" = "$activation_inode"
test "$(cat "$legacy/marker")" = 'previous layout witness'
rm "$legacy/marker"
rmdir "$legacy"
printf '%s\n' 'GridGrind native lifecycle verified: legacy-layout-refusal'

# Keep unrelated bin entries. Remove the archive and make Java invocation fail if attempted.
printf '%s\n' 'another command' > "$bin/caller.marker"
rm "$archive"
test ! -e "$archive"
export JDK_JAVA_OPTIONS=--gridgrind-qualification-deliberately-invalid
if "$java" -version >java-denial.stdout 2>java-denial.stderr; then
    exit 1
fi
test -s java-denial.stderr
"$installer" uninstall >uninstall.stdout
grep -Fx 'GridGrind was removed.' uninstall.stdout
"$installer" uninstall >uninstall-again.stdout
grep -Fx 'GridGrind is not installed.' uninstall-again.stdout
test ! -e "$launcher"
test ! -L "$launcher"
test ! -L "$root"
if [ -d "$root" ]; then
    test -z "$(find "$root" -mindepth 1 -maxdepth 1 -print)"
fi
test "$(cat caller.marker)" = 'caller data'
test "$(cat "$bin/caller.marker")" = 'another command'
test -z "$(find "$HOME" "$bin" -mindepth 1 -maxdepth 1 -name '.gridgrind-stage-*' -print)"
printf '%s\n' 'GridGrind native lifecycle verified: offline-uninstall'
