#!/usr/bin/env bash
# Runs the updater against a made-up release: curl, dpkg-query, sudo and apt-get are stand-ins,
# so nothing is downloaded or installed.
# The stand-ins expand their variables when they run.
# shellcheck disable=SC2016
set -euo pipefail
here="$(cd "$(dirname "$0")" && pwd)"
tmp="$(mktemp -d)"
trap 'rm -rf "$tmp"' EXIT
export HOME="$tmp/home" XDG_STATE_HOME="$tmp/state" FIXTURE="$tmp/release"
mkdir -p "$tmp/bin" "$FIXTURE" "$HOME"
unset RUSTY_TEAMS_REPO

stub() { printf '#!/usr/bin/env bash\n%s\n' "$2" >"$tmp/bin/$1"; chmod +x "$tmp/bin/$1"; }
stub dpkg-query '[[ -n "$INSTALLED" ]] || exit 1; printf "%s %s" "${STATUS:-installed}" "$INSTALLED"'
stub notify-send 'echo "notify $*" >>"$FIXTURE/calls"'
stub id 'echo 1000'
stub sudo '[[ "$SUDO_OK" = 1 ]] || exit 1; shift; exec "$@"'
stub apt-get 'echo "apt-get $*" >>"$FIXTURE/calls"'
stub curl '
while [[ $# -gt 1 ]]; do [[ "$1" = -o ]] && output="$2"; shift; done
echo "$1" >>"$FIXTURE/urls"
case "$1" in
  */releases/latest) printf %s "$LATEST" ;;
  *) cp "$FIXTURE/${1##*/}" "$output" ;;
esac'
export PATH="$tmp/bin:$PATH"

case "$(dpkg --print-architecture)" in amd64) arch=x86_64 ;; *) arch=aarch64 ;; esac
deb="rusty-teams-0.12.0-linux-$arch.deb"
releases=https://github.com/taghouttarek/rusty-teams/releases

run() { # expected exit code, expected text, arguments
  local want="$1" text="$2" code=0 out
  shift 2
  : >"$FIXTURE/calls"
  out="$(bash "$here/auto-update/update-rusty-teams" "$@" </dev/null 2>&1)" || code=$?
  [[ "$code" = "$want" && "$out" == *"$text"* ]] ||
    { echo "FAIL: wanted $want '$text', got $code: $out" >&2; exit 1; }
}
installs() { grep -c '^apt-get .*install' "$FIXTURE/calls" || true; }
expect_installs() { [[ "$(installs)" = "$1" ]] || { echo "FAIL: $(installs) installs, wanted $1" >&2; exit 1; }; }

export SUDO_OK=1 INSTALLED=0.11.0-1 LATEST="$releases/tag/v0.12.0"
echo package >"$FIXTURE/$deb"
(cd "$FIXTURE" && sha256sum "$deb" >SHA256SUMS)

run 0 "Installed rusty-teams 0.12.0"; expect_installs 1
grep -q "^$releases/latest$" "$FIXTURE/urls" || { echo "FAIL: not this fork's releases" >&2; exit 1; }
run 0 "Update available: 0.11.0 -> 0.12.0" --check; expect_installs 0
INSTALLED=0.12.0-1 run 0 "Up to date"; expect_installs 0
INSTALLED=0.13.0-1 run 0 "Up to date"; expect_installs 0
STATUS=config-files run 1 "not installed"; expect_installs 0
INSTALLED='' run 1 "not installed"; expect_installs 0
LATEST="$releases" run 0 "no release yet"; expect_installs 0
SUDO_OK=0 run 0 "needs a password"; expect_installs 0
run 2 "usage" --other; expect_installs 0
echo tampered >"$FIXTURE/$deb"
run 1 "does not match"; expect_installs 0
echo "0000  other.deb" >"$FIXTURE/SHA256SUMS"
run 1 "does not match"; expect_installs 0
echo "auto-update ok"
