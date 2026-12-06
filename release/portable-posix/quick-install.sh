#!/bin/sh
# Use this body with sh -c and pass installer-mode arguments after argv[0].
set -eu
umask 077
check_curl() {
    info=$(curl -q --version) || return 1
    IFS=' ' read -r program version _ <<CURL_VERSION
$info
CURL_VERSION
    [ "$program" = curl ] && [ -n "$version" ] || return 1
    major=${version%%.*}; rest=${version#*.}; minor=${rest%%.*}
    case $major:$minor in *[!0-9:]*|:*|*:) return 1 ;; esac
    [ "$major" -gt 8 ] || { [ "$major" -eq 8 ] && [ "$minor" -ge 4 ]; }
}
check_curl || { printf "%s\n" "GridGrind online installation requires curl 8.4.0 or later." >&2; exit 1; }
test "$(find -H /tmp -prune -type d -user root -perm -1000 -print)" = /tmp ||
    { printf '%s\n' 'GridGrind requires the system sticky temporary directory.' >&2; exit 1; }
script=$(mktemp /tmp/gridgrind-bootstrap.XXXXXXXX)
trap 'rm -f -- "$script"' EXIT
trap 'exit 1' HUP INT TERM
curl -q --proto "=https" --proto-redir "=https" -fsSL --max-redirs 5 --max-time 60 \
    --max-filesize 1048576 -o "$script" https://github.com/resoltico/GridGrind/releases/latest/download/install.sh
test "$(wc -c < "$script")" -le 1048576
IFS= read -r header < "$script"
test "$header" = "#!/bin/sh"
test "$(tail -n 1 "$script")" = "# End of GridGrind bootstrap"
/bin/sh -n "$script"
/bin/sh "$script" "$@"
