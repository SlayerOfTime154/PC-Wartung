#!/bin/sh
# PC Maintenance for Linux - starter. Passes all options on, e.g.: sh start-pc-maintenance.sh --dry-run
# PC Maintenance für Linux - Starter. Reicht alle Optionen durch, z. B.: sh start-pc-maintenance.sh --dry-run
DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
if ! command -v python3 >/dev/null 2>&1; then
    echo "python3 not found. Install it first (e.g. sudo apt install python3)."
    echo "python3 nicht gefunden. Bitte zuerst installieren (z. B. sudo apt install python3)."
    exit 1
fi
exec python3 "$DIR/pc_maintenance.py" "$@"
