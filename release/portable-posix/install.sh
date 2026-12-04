#!/bin/sh
set -eu
umask 077

fail() { printf '%s\n' "$*" >&2; exit 1; }

mode=install
bin=
archive=
while [ "$#" -gt 0 ]; do
    case $1 in
        --help)
            [ "$#" -eq 1 ] && [ "$mode" = install ] && [ -z "$bin$archive" ] || fail 'Use --help by itself.'
            printf '%s\n' 'GridGrind installer [--archive FILE | --uninstall] [--install-dir ABSOLUTE_DIR]'
            exit 0 ;;
        --uninstall)
            [ "$mode" = install ] && [ -z "$archive" ] || fail 'Specify one installer mode.'
            mode=uninstall ;;
        --install-dir|--archive)
            [ "$#" -ge 2 ] || fail "Pass a value for $1."
            case $2 in ''|--*) fail "Pass a value for $1." ;; esac
            if [ "$1" = --install-dir ]; then
                [ -z "$bin" ] || fail 'Specify the installation directory once.'
                bin=$2
            else
                [ "$mode" = install ] && [ -z "$archive" ] || fail 'Specify one installer mode.'
                archive=$2
            fi
            shift ;;
        *) fail "Unknown installer option: $1" ;;
    esac
    shift
done

case $(uname -s):$(uname -m) in
# TARGETS
    *) fail 'GridGrind has no installer for this OS and process architecture.' ;;
esac
# RELEASE URL

check_curl() {
    info=$(curl -q --version) || fail 'GridGrind requires curl 8.4.0 or later.'
    IFS=' ' read -r program version _ <<CURL_VERSION
$info
CURL_VERSION
    [ "$program" = curl ] && [ -n "$version" ] || fail 'GridGrind requires curl 8.4.0 or later.'
    major=${version%%.*}; rest=${version#*.}; minor=${rest%%.*}
    case $major:$minor in *[!0-9:]*|:*|*:) fail 'Cannot determine curl version.' ;; esac
    [ "$major" -gt 8 ] || { [ "$major" -eq 8 ] && [ "$minor" -ge 4 ]; } ||
        fail 'GridGrind requires curl 8.4.0 or later for bounded transfers.'
}

fetch() {
    curl -q --proto '=https' --proto-redir '=https' --fail --silent --show-error --location \
        --max-redirs 5 --connect-timeout 15 --max-time 300 --max-filesize "$(($2 + 1))" \
        --output "$temp/$1" "$base/$1"
    [ "$(wc -c < "$temp/$1")" -eq "$2" ] || fail "Download length differs: $1"
    if [ "$platform" = mac ]; then
        hash=$(/usr/bin/shasum -a 256 < "$temp/$1")
    else
        hash=$(sha256sum < "$temp/$1")
    fi
    [ "${hash%% *}" = "$3" ] || fail "Download SHA-256 differs: $1"
}

linux_download_directory() {
    location=$1
    case $location in /*) ;; *) fail 'Use an absolute physical Linux download directory.' ;; esac
    if printf '%s' "$location" | LC_ALL=C grep -q '[[:cntrl:]]'; then
        fail 'Invalid Linux download directory.'
    fi
    [ "$(realpath -e -- "$location")" = "$location" ] && [ -d "$location" ] ||
        fail 'Use an existing physical Linux download directory.'
    uid=$(id -u)
    current=$location
    while :; do
        info=$(stat -c '%u %a' -- "$current") || fail 'Cannot inspect the Linux download directory.'
        owner=${info%% *}
        mode=${info#* }
        case $mode in ''|*[!0-7]*) fail 'Cannot inspect Linux directory permissions.' ;; esac
        permissions=$((0$mode))
        if [ "$current" = "$location" ]; then
            [ "$owner" = "$uid" ] && [ "$((permissions & 07022))" -eq 0 ] ||
                fail 'The Linux download directory must be account-owned and writable only by your account.'
        else
            [ "$owner" = "$uid" ] || [ "$owner" = 0 ] ||
                fail 'An ancestor of the Linux download directory has an unsafe owner.'
            [ "$((permissions & 0022))" -eq 0 ] || [ "$((permissions & 01000))" -ne 0 ] ||
                fail 'An ancestor of the Linux download directory has unsafe permissions.'
        fi
        [ "$current" != / ] || break
        current=${current%/*}
        current=${current:-/}
    done
    mount=$(findmnt --noheadings --output FSTYPE,VFS-OPTIONS --target "$location") ||
        fail 'Cannot identify the Linux download mount.'
    IFS=' ' read -r filesystem options <<LINUX_MOUNT
$mount
LINUX_MOUNT
    [ "$filesystem" = ext4 ] || fail 'The Linux download directory requires local ext4.'
    case ,$options, in *,noexec,*) fail 'The Linux download mount prohibits executables.' ;; esac
    printf '%s\n' "$location"
}

check_curl
case $platform in
    linux)
        command -v sha256sum >/dev/null || fail 'GridGrind Linux online installation requires sha256sum.'
        command -v findmnt >/dev/null || fail 'GridGrind Linux online installation requires findmnt.'
        download_parent=$(linux_download_directory "${bin:-${HOME:-}}")
        temp=$(mktemp -d "$download_parent/.gridgrind-download.XXXXXXXX") ;;
    mac) temp=$(mktemp -d) ;;
esac
trap 'rm -rf -- "$temp"' EXIT
trap 'exit 1' HUP INT TERM
fetch "$helper" "$helper_size" "$helper_sha"
if [ "$mode" = uninstall ]; then
    set -- --uninstall
else
    if [ -z "$archive" ]; then
        fetch "$package" "$package_size" "$package_sha"
        archive=$temp/$package
    fi
    set -- --archive "$archive"
fi
if [ -n "$bin" ]; then
    set -- "$@" --install-dir "$bin"
fi
case $platform in
    mac) /bin/sh "$temp/$helper" "$@" ;;
    linux) chmod 700 "$temp/$helper"; "$temp/$helper" "$@" ;;
esac
# End of GridGrind bootstrap
