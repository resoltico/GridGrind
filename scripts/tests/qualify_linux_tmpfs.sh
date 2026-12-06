#!/bin/sh
# Exercise exact staged ARM64 assets in an isolated Docker VM with fixture HTTPS downloads.
set -eu
[ "$#" -eq 3 ] || { printf '%s\n' 'Usage: qualify_linux_tmpfs.sh ABSOLUTE_ASSET_DIRECTORY VERSION IMAGE' >&2; exit 2; }
assets=$1
release=$2
image=$3
case $assets in /*) ;; *) exit 2 ;; esac
case $release in ''|*[!0-9a-zA-Z.+-]*) exit 2 ;; esac
root=$(CDPATH='' cd -- "$(dirname -- "$0")/../.." && pwd -P)
archive="gridgrind-$release-linux-arm64.tar.gz"

qualify() (
    mount_mode=$1
    container=$(docker run -d --rm --pull=never --platform linux/arm64 --network none \
        --tmpfs "/tmp:mode=1777,$mount_mode" --mount type=volume,destination=/native "$image" sleep 1800)
    trap 'docker stop "$container" >/dev/null' EXIT
    docker exec "$container" /bin/sh -eu -c '
uname -a
cat /etc/os-release
findmnt -no TARGET,FSTYPE,VFS-OPTIONS -T /tmp
findmnt -no TARGET,FSTYPE,VFS-OPTIONS -T /native
mkdir -m 755 /native/staged /native/tools
mkdir -m 700 /native/online /native/offline /native/negative /native/writable
chown 65534:65534 /native/online /native/offline /native/negative /native/writable
mkdir -m 777 /native/unsafe
'
    for name in install.sh install-gridgrind-linux-arm64 "$archive"; do
        docker cp "$assets/$name" "$container:/native/staged/$name"
    done
    docker cp "$root/release/portable-posix/quick-install.sh" "$container:/native/staged/quick-install.sh"
    docker exec -i "$container" /bin/sh -eu -c 'cat >/native/tools/curl; chmod 755 /native/tools/curl' <<'CURL_FIXTURE'
#!/bin/sh
set -eu
if [ "$2" = --version ]; then
    echo 'curl 8.19.0 fixture'
    exit
fi
while [ "$#" -gt 2 ]; do shift; done
case "$2" in
    https://github.com/resoltico/GridGrind/releases/latest/download/install.sh)
        case "$1" in /tmp/gridgrind-bootstrap.*) ;; *) exit 91 ;; esac ;;
    "https://github.com/resoltico/GridGrind/releases/download/v$GRIDGRIND_FIXTURE_VERSION/"*)
        case "$1" in /native/online/.gridgrind-download.*/*) ;; *) exit 92 ;; esac ;;
    *) exit 93 ;;
esac
printf '%s\t%s\n' "$2" "$1" >> "$REQUESTS"
cp "/native/staged/${2##*/}" "$1"
CURL_FIXTURE
    docker exec -i --user 65534:65534 --env "GRIDGRIND_FIXTURE_VERSION=$release" "$container" \
        /bin/sh -eux -s -- "$archive" <<'GUEST'
archive=$1
unset TMPDIR
export PATH=/native/tools:/usr/bin:/bin
export REQUESTS=/native/writable/requests
expect_refusal() {
    diagnostic=$1
    shift
    if "$@" >/native/writable/refusal.stdout 2>/native/writable/refusal.stderr; then exit 90; fi
    grep -F "$diagnostic" /native/writable/refusal.stderr
    test ! -e /native/negative/.local
}
export HOME=/native/negative
# Check root authority and reject a corrupt package of exactly the pinned length.
expect_refusal /native/unsafe /native/staged/install-gridgrind-linux-arm64 \
    install --data-dir /native/unsafe --archive "/native/staged/$archive"
cp "/native/staged/$archive" /tmp/wrong-archive.tar.gz
printf 'X' | dd of=/tmp/wrong-archive.tar.gz bs=1 count=1 conv=notrunc
expect_refusal SHA-256 /native/staged/install-gridgrind-linux-arm64 install --archive /tmp/wrong-archive.tar.gz
unlink /tmp/wrong-archive.tar.gz
expect_refusal 'The Linux download directory must be account-owned' \
    env HOME=/native/unsafe /bin/sh /native/staged/install.sh install
test ! -e "$REQUESTS"
export HOME=/native/offline
cp "/native/staged/$archive" /tmp/test-archive.tar.gz
/native/staged/install-gridgrind-linux-arm64 install --archive /tmp/test-archive.tar.gz
"$HOME/.local/bin/gridgrind" version --format structured
unlink /tmp/test-archive.tar.gz
/native/staged/install-gridgrind-linux-arm64 uninstall
test ! -e "$HOME/.local/bin/gridgrind"
export HOME=/native/online
/bin/sh -c "$(cat /native/staged/quick-install.sh)" gridgrind-bootstrap
"$HOME/.local/bin/gridgrind" version --format structured
/bin/sh -c "$(cat /native/staged/quick-install.sh)" gridgrind-bootstrap uninstall
test ! -e "$HOME/.local/bin/gridgrind"
test "$(grep -Fc "$archive" "$REQUESTS")" = 1
test "$(grep -Fc install-gridgrind-linux-arm64 "$REQUESTS")" = 2
test -z "$(find "$HOME" -maxdepth 1 -name '.gridgrind-download.*' -print)"
test -z "$(find /tmp -maxdepth 1 -name '.gridgrind-stage-*' -print)"
while read -r url path; do
    test ! -e "$path"
done < "$REQUESTS"
cat "$REQUESTS"
GUEST
)
qualify exec
qualify noexec
