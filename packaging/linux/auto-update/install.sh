#!/usr/bin/env bash
# Turns daily updates of the rusty-teams .deb on for this user, or off again.
#
#   packaging/linux/auto-update/install.sh [--remove]
set -euo pipefail
here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
bin="$HOME/.local/bin/update-rusty-teams"
units="${XDG_CONFIG_HOME:-$HOME/.config}/systemd/user"

case "${1:-}" in
  --remove)
    systemctl --user disable --now update-rusty-teams.timer || true
    rm -f "$bin" "$units/update-rusty-teams.service" "$units/update-rusty-teams.timer"
    systemctl --user daemon-reload
    echo "Automatic updates are off."
    ;;
  '')
    install -Dm755 "$here/update-rusty-teams" "$bin"
    install -Dm644 -t "$units" "$here/update-rusty-teams.service" "$here/update-rusty-teams.timer"
    systemctl --user daemon-reload
    systemctl --user enable --now update-rusty-teams.timer
    echo "Automatic updates are on. Log: ${XDG_STATE_HOME:-$HOME/.local/state}/update-rusty-teams.log"
    ;;
  *) echo "usage: install.sh [--remove]" >&2; exit 2 ;;
esac
