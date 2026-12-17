#!/bin/sh
# PC Maintenance for Linux - starter. Passes all options on, e.g.: sh start-pc-maintenance.sh --dry-run
# PC Maintenance für Linux - Starter. Reicht alle Optionen durch, z. B.: sh start-pc-maintenance.sh --dry-run
DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
if ! command -v python3 >/dev/null 2>&1; then
    echo "python3 not found. Install it with the package manager of your distribution, e.g.:"
    echo "python3 nicht gefunden. Bitte mit der Paketverwaltung der Distribution installieren, z. B.:"
    echo "  Debian/Ubuntu/Mint: sudo apt install python3      Fedora/RHEL: sudo dnf install python3"
    echo "  openSUSE: sudo zypper install python3             Arch/Manjaro: sudo pacman -S python"
    echo "  Alpine: doas apk add python3                      Void: sudo xbps-install python3"
    echo "  Solus: sudo eopkg it python3                      NixOS: nix-shell -p python3"
    exit 1
fi
exec python3 "$DIR/pc_maintenance.py" "$@"
