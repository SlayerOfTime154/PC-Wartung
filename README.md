# PC Maintenance

*Deutsche Version weiter unten.*

Modular PC maintenance with a menu, in English or German, for **Windows 10/11** and **Linux**.

- **Windows** (`Wartung.ps1`, PowerShell): restore point, driver cleanup and backup, Windows and driver updates, programs via winget, Office update, Defender, cleanup, drive and system checks, reports, hardware inventory, Win11Debloat and restart options (safe mode, UEFI/BIOS).
- **Linux** (`linux/`, Python 3): the same ideas for practically every distribution: Debian, Ubuntu, Mint, Fedora, RHEL/Alma/Rocky, openSUSE, Arch, Manjaro, EndeavourOS, Alpine, Void, Solus, Fedora Silverblue/Kinoite/Bazzite, openSUSE MicroOS/Aeon, SteamOS (Steam Deck, Steam Machine or your own PC); NixOS and Gentoo in display mode. See [Linux version](#linux-version).

## Files

| File | Purpose |
|---|---|
| `Start-Wartung.bat` | Double-click launcher. Starts `Wartung.ps1` and passes on all parameters. |
| `Wartung.ps1` | The script itself. Requests administrator rights on its own. |
| `LICENSE` | MIT license for this project. |
| `THIRD_PARTY_NOTICES.md` | License of the embedded Win11Debloat package. |
| `linux/pc_maintenance.py` | Linux version (Python 3.6+, no extra packages). |
| `linux/start-pc-maintenance.sh` | Starter for the Linux version. |

## How to use

1. Put `Start-Wartung.bat` and `Wartung.ps1` in the same folder, e.g. on a USB stick.
2. Double-click `Start-Wartung.bat` and confirm the administrator prompt.
3. On the first start an info page explains how everything works. Show it again any time with `H` in the menu.
4. In the menu enter numbers (e.g. `3,6,11`), `S` for the standard run, `E` for settings.

Try it first without changing anything:

```bat
Start-Wartung.bat -NurAnzeigen
```

### Language

The language follows Windows: German Windows → German, any other language → English. Change it in the menu under `E` (item 4) or at start:

```bat
Start-Wartung.bat -Sprache de
```

The language is also passed on to the Win11Debloat window (its console menu is always English).

### Examples without the menu

```bat
Start-Wartung.bat -Module Treiber,Winget
Start-Wartung.bat -NurAnzeigen
Start-Wartung.bat -Unbeaufsichtigt
Start-Wartung.bat -AufgabeEinrichten -MitZeitplan
Start-Wartung.bat -Startmodus Firmware
Start-Wartung.bat -SelbstUpdate
Start-Wartung.bat -ComputerName PC1,PC2
```

Parameter names are German: `-NurAnzeigen` = show only, `-Unbeaufsichtigt` = unattended, `-Module` = modules, `-AufgabeEinrichten` = set up scheduled task, `-MitZeitplan` = every 4 weeks, `-Startmodus` = restart mode, `-Sprache` = language, `-SelbstUpdate` = self-update, `-ComputerName` = read-only status of other Windows PCs (needs PowerShell remoting there: `Enable-PSRemoting`). All are described in the header of `Wartung.ps1` (or `Get-Help .\Wartung.ps1 -Full`).

Logs and settings are stored in `Documents\Wartung-Logs`, driver backups in `Documents\Wartung-Backups` (changeable under [E] > 6).

### Self-update

`U` in the menu (or `-SelbstUpdate`) looks on GitHub for a newer version of `Wartung.ps1` and `Start-Wartung.bat` and installs it after asking. Before the old file is replaced, the new one is checked (complete download, version number, PowerShell syntax, checksum of the embedded Win11Debloat package); if a check fails, nothing is changed. The old file stays as `Wartung.ps1.bak`. Once a day the menu checks quietly and shows a line when a new version is there (switch off under `E`, item 5). In a Git clone it only points to `git pull`. Versions from before 2026-12-17.2 have no self-update yet: download them once more by hand.

## Modules

`*` = part of the standard run (`S`). `Komplett` (`K`) runs everything except the modules marked "interactive".

| Module (`-Module` name) | What it does |
|---|---|
| Restore point (`Restore`) * | Creates a restore point first |
| Driver backup (`TreiberBackup`) | Exports all third-party drivers |
| Driver cleanup (`Treiber`) * | Removes driver packages without a device, asks for packages of devices not connected, optionally removes ghost devices (with backup) |
| Driver updates (`TreiberUpdate`) * | New drivers from Windows Update |
| Driver inventory (`TreiberInventur`) | Report with devices and packages in 5 sections, as TXT + CSV in `Documents\Wartung-Logs` (display only) |
| Problem devices (`Problemgeraete`), interactive | Connected devices with an error: choose, back up, remove the device and its driver package |
| Windows updates (`WinUpdate`) | Software updates from Windows Update |
| Repair Windows Update (`WUReparatur`), interactive | Stops the update services, renames the update cache (`SoftwareDistribution`, `catroot2`) to `.old`, starts the services again |
| Programs (`Winget`) * | Updates programs and Store apps with winget, plus Chocolatey and Scoop if installed |
| Microsoft 365 / Office (`Office`) * | Starts the Office update |
| Defender (`Defender`) | Signatures + quick scan |
| Security check (`Sicherheit`) * | Traffic light for firewall, UAC, BitLocker, Defender, Secure Boot, TPM, SMB1 (read only) |
| Clean up (`Aufraeumen`) | Temp files, component store, recycle bin |
| Browser cache (`Browser`) | Clears the cache of Edge, Chrome, Brave, Firefox; asks before closing a running browser |
| Archive (`Archiv`) | Deletes old logs and driver backups |
| Warnings (`Warnungen`) * | Free space, disks, uptime, time since last maintenance |
| Export report (`Export`) | Status as HTML + JSON, including security check and history |
| Support package (`Supportpaket`) | ZIP with logs, report, system info, program list, error events for someone who helps you |
| System files (`Integritaet`) | DISM + SFC |
| Drives (`Laufwerke`) | Health/SMART, usage, chkdsk, TRIM |
| Largest folders (`GrosseOrdner`) | Shows what fills the system drive (display only) |
| Network (`Netzwerk`) | DNS flush, test, network bridge check (RSC/LSO), optional reset (asks a second time if a static IP or a network bridge is set up) |
| System report (`Bericht`) | Uptime, RAM, startup, errors, crashes |
| Check startup (`Autostart`) | Flags startup entries with missing files or invalid signatures (display only) |
| Hardware inventory (`Inventar`) | Board, BIOS, CPU, RAM, GPU, TPM |
| Battery report (`Akku`) | Battery health (design vs. full charge capacity) and the Windows battery report (laptops only) |
| Memory test (`Speichertest`), interactive | Opens Windows Memory Diagnostic |
| Debloat (`Debloat`), interactive | Win11Debloat (version 2026.12.28-r2, embedded): window, console menu, default profile, light profile, gaming profile (privacy, ads and AI off; Xbox, Game Bar, Store and drivers stay), repeat last selection, show status, undo single settings |
| Restart options (`Startoptionen`), interactive | Safe mode, UEFI/BIOS, advanced startup, boot another system once (e.g. SteamOS on a second SSD) |
| Privacy check (`DebloatStatus`) | Shows which Win11Debloat settings (telemetry, ads, Copilot, Recall, Bing, Edge, ...) are active according to the registry and which default bloat apps are installed (display only; also in the HTML report) |

Every run (except `-NurAnzeigen`) is saved in `Documents\Wartung-Logs\verlauf.json` (last 50 runs). The summary compares free space and notes with the previous run; the HTML report shows the last 10 runs.

## Important

- Browser cache and battery report work on the Windows account that confirmed the administrator prompt. If you type in a different administrator account there, that account's browser cache is cleared.
- Do not edit anything below the `###DEBLOAT-PAKET` line at the end of `Wartung.ps1`; it is verified by SHA-256.
- Save `Wartung.ps1` only as UTF-8 with BOM, otherwise Windows PowerShell 5.1 shows special characters wrongly.
- Downloading from GitHub: green **Code** button > **Download ZIP**. Windows may mark the file as "from the internet": right-click the ZIP > Properties > tick **Unblock**, then extract.

## Driver cleanup: how it decides

1. All devices, also those not connected right now, are matched to their driver package. Every run starts from a fresh inventory; `oemNN.inf` numbers are never stored, because Windows reuses them.
2. Each third-party package gets one of three levels:
   - **removed** (without asking in unattended runs, with one question in the menu): no device at all uses it (0/0);
   - **only after asking** (menu only): only devices that are not connected use it (e.g. a phone or printer);
   - **never**: used by a connected device, class `Extension` (Windows maps extensions to no device although they are active, so they are only reported), Microsoft packages, printer/scanner drivers, the exception list, and the newest version of a driver family that belongs to a device.
3. A driver family is provider + class + INF name pattern (digits do not count), so AMD builds like `u0206168.inf` and `amdwin-u0412345.inf` are one family.
4. Before anything is deleted a driver backup must exist (folder selectable under [E] > 6, also on a drive excluded from maintenance). Without a valid backup nothing is deleted.
5. Packages are deleted with `pnputil /delete-driver` without `/uninstall` and without `/force`, so Windows refuses packages that are still needed. Exit codes 0 and 3010 count as success; the pnputil text is not evaluated because it is translated.
6. Ghost devices (USB, HID, monitor, audio endpoints and similar that are not connected) are removed only after asking or with `-GeisterEntfernen`. Windows entries (WAN miniport, MIDI, volume snapshots, RRAS), printers and the exception list stay. The list is saved as CSV first.
7. Driver dates are shown as YYYY-MM-DD and are for information only. Nothing is deleted because of its age.
8. Dry run: `-NurAnzeigen` or `-WhatIf`. The log shows the number of packages before and after.

Exception list ([E] > 6): providers (part of the name), original INF names (`*` allowed) and device IDs (part, e.g. `VID_04E8`). Packages that match are never deleted.

To undo: unpack the backup ZIP, then `pnputil /add-driver "<folder>\*.inf" /subdirs /install`. If a removed problem device (e.g. an audio effects component) comes back after a restart, a manufacturer app usually installed it again; uninstall that app under Settings > Apps > Installed apps.

The **Driver updates** module shows the installed and the new version side by side for each update offered by Windows Update.

## Linux version

`linux/pc_maintenance.py` is a separate program for Linux with the same menu, the same two languages, HTML/JSON report, history and support package. It only needs Python 3.6 or newer (pre-installed on almost every distribution) and no extra packages. It is written for Linux in general, not for one distribution: it finds the package system itself.

| Package system | Distributions (examples) | Updates |
|---|---|---|
| apt | Debian, Ubuntu, Linux Mint, Pop!_OS, Zorin, elementary, Kali, Raspberry Pi OS | installs |
| dnf / yum | Fedora, RHEL, AlmaLinux, Rocky, CentOS Stream, Nobara | installs |
| zypper | openSUSE Leap and Tumbleweed, SLES | installs |
| pacman | Arch, Manjaro, EndeavourOS, Garuda, CachyOS | installs |
| apk | Alpine, postmarketOS | installs |
| xbps | Void Linux | installs |
| eopkg | Solus | installs |
| rpm-ostree | Fedora Silverblue, Kinoite, Bazzite, Aurora, Bluefin | prepares a new system image, active after restart |
| transactional-update | openSUSE MicroOS, Aeon, Kalpa | prepares a new snapshot, active after restart |
| nix | NixOS | shows the command (the system is changed through its configuration) |
| portage | Gentoo | shows the command (updates are compiled and need decisions) |
| steamos-update | SteamOS 3 (Steam Deck, Steam Machine, PC) | installs after asking, like Settings > System in Steam; active after restart |

It also works without systemd (Alpine, Void, Devuan, Artix, Gentoo with OpenRC): kernel messages from `dmesg` instead of the journal, services from OpenRC or runit, the monthly run via cron. Administrator rights come from `sudo` or `doas`.

```bash
sh linux/start-pc-maintenance.sh             # menu
sh linux/start-pc-maintenance.sh --dry-run   # check only, change nothing
sh linux/start-pc-maintenance.sh --list      # list the modules
sh linux/start-pc-maintenance.sh -m Updates Sicherheit
```

It asks for administrator rights itself (sudo or doas). Always start it with `sh ...` (that also works from a USB stick, where files cannot be marked as executable).

| Module (`-m` name) | What it does |
|---|---|
| Snapshot (`Snapshot`) * | Timeshift or Snapper snapshot before changes (if installed) |
| System updates (`Updates`) * | All packages via the package system of the distribution (table above) |
| Apps (`Apps`) * | Flatpak and Snap apps |
| Firmware updates (`Firmware`) * | BIOS/device firmware via fwupd, installed only after asking |
| Old packages and kernels (`Pakete`) * | Unneeded packages and old kernels (apt, dnf, Void with vkpurge); orphans on Arch, Void and Solus after asking |
| Drivers and firmware (`Treiber`) * | Devices without a driver, missing firmware, DKMS modules not built for the running kernel or left from removed kernels, `ubuntu-drivers`/`mhwd` if present; removes leftover module folders of removed kernels (backup as tar.gz first; only where the package system can confirm it, i.e. apt, dnf, zypper, pacman) |
| Driver inventory (`TreiberInventur`) | Report: devices without a driver, missing firmware, module folders, DKMS, devices with a driver, modules outside the kernel (display only) |
| Repair package management (`Reparatur`), interactive | Half-finished installs, stale lock, cache, package database (per package system) |
| Virus scan (`Virenscan`) | ClamAV, if installed: updates signatures, scans Downloads and `/tmp`, deletes nothing |
| Security check (`Sicherheit`) * | Firewall, Secure Boot, disk encryption, TPM, automatic updates, SSH server, AppArmor/SELinux |
| Clean up (`Aufraeumen`) | Package cache, journal older than 4 weeks, old Snap versions, unused Flatpak runtimes, thumbnails, trash (asks) |
| Browser cache (`Browser`) | Firefox, Chrome, Chromium, Edge, Brave, Vivaldi, LibreWolf (also Flatpak/Snap versions) |
| Archive (`Archiv`) | Deletes old logs |
| Warnings (`Warnungen`) * | Free space, SMART, restart needed, failed services, time since last maintenance |
| Export report (`Export`) | HTML + JSON, including security check and history |
| Support package (`Supportpaket`) | ZIP with logs, report, system info, package list, error messages |
| Check system files (`Integritaet`) | Compares installed files with the package checksums (`dpkg --verify`/`debsums`, `rpm -Va`, `pacman -Qkk`, `apk audit`, `xbps-pkgdb`, `nix-store --verify`); read only |
| Drives (`Laufwerke`) | SMART, usage, Btrfs error counters, TRIM |
| Largest folders (`GrosseOrdner`) | What fills `/` (display only) |
| Network (`Netzwerk`) | Connection, DNS, optional NetworkManager restart |
| System report (`Bericht`) | RAM, load, failed services, out-of-memory, hardware errors, error sources |
| Check startup (`Autostart`) | Startup entries with missing programs or not from a package, enabled services |
| Hardware inventory (`Inventar`) | Device, BIOS, CPU, RAM sticks, GPU, disks |
| Battery report (`Akku`) | Design vs. current capacity, charge cycles (laptops) |
| Memory test (`Speichertest`), interactive | Memtest86+ in the boot menu, or a quick test with memtester |
| Restart options (`Startoptionen`), interactive | Restart into the UEFI/BIOS settings, normal restart, restart once into another system (e.g. Windows on the other SSD) |

Optional tools are used when installed and otherwise named with the package to install: `smartmontools`, `fwupd`, `timeshift`, `dmidecode`, `pciutils`, `memtester`, `clamav`.

- Self-update: `U` in the menu or `--self-update` (with `--dry-run` only check). The new file is checked first (complete download, version number, Python syntax); the old one stays as `pc_maintenance.py.bak`. Once a day the menu checks quietly (switch off under `E`). In a Git clone it only points to `git pull`.
- Other Linux PCs over SSH, read only: `sh linux/start-pc-maintenance.sh --remote user@pc2 pc3`. Shows free space, disks, warnings and saves an HTML/JSON report per PC. The target only needs a running SSH server and `python3`; nothing is copied there or changed (the program is sent through the SSH connection and only held in memory). Login with an SSH key or password as usual.
- Monthly unattended run: `sh linux/start-pc-maintenance.sh --install-timer` (systemd timer, or cron in `/etc/cron.monthly` or `/etc/periodic/monthly` without systemd; remove with `--remove-timer`).
- Entry in the application menu: `sh linux/start-pc-maintenance.sh --install-shortcut`.
- Data, settings, logs and history: `~/.local/share/pc-maintenance`. Reports: `~/Documents/PC-Maintenance-Reports` (next to the script when it runs from a USB stick).
- `--dry-run` still reloads the package lists (e.g. `apt-get update`) so that it can show available updates. It installs and deletes nothing.
- If Python 3 is missing, the starter shows the install command for the common distributions.

### SteamOS (Steam Deck, Steam Machine or PC)

1. Switch to Desktop mode (Steam button > Power > Switch to Desktop).
2. Set a password for your user (on the Steam Deck: `deck`) once, if you have not done so: open Konsole and type `passwd`. Without it `sudo` does not work.
3. Download the ZIP from GitHub, unpack it, then in Konsole: `sh ~/Downloads/PC-Wartung-main/linux/start-pc-maintenance.sh`
4. Optional: `--install-shortcut` puts "PC Maintenance" into the application menu.

SteamOS is a read-only system image that Valve replaces as a whole. The program therefore does not touch pacman there: system updates go through `steamos-update` (the same as in Steam), apps through Flatpak. It also shows whether the write protection (`steamos-readonly`) is on.

### SteamOS on your own PC (second SSD, dual boot with Windows)

Status when this was written (Valve FAQ, December 2026): SteamOS for your own PC is a **beta**. Valve supports **AMD graphics** only; NVIDIA is not supported yet. With an NVIDIA card, Bazzite is the better choice (also supported by this program). Check Valve's current FAQ before you start.

1. Download the SteamOS recovery image for "Deck/Machine/PC" from Valve (store.steampowered.com/steamos) and write it to a USB stick (on Windows e.g. with Rufus).
2. Turn **Secure Boot off** in the UEFI/BIOS; SteamOS does not start with it on. Note: some games with anti-cheat on Windows require Secure Boot.
3. **Important:** the installer option "Wipe Device & Install SteamOS" erases the target drive completely. To be safe, **unplug the Windows SSD** while installing and plug it back in afterwards.
4. After that you choose the system with the boot menu of the motherboard (often F8, F11 or F12), or with this program: Windows `Startoptionen` > [9], Linux/SteamOS `Startoptionen` > [3]. That restarts into the other system once; the next start is the default again.
5. If the Windows clock is off by one or more hours after using SteamOS: Linux keeps the hardware clock in UTC, Windows in local time. Fix once in Windows as administrator: `reg add HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f`

On SteamOS the program reports an NVIDIA card, shows Secure Boot "off" as expected, and points missing firmware to Valve's SteamOS issue tracker, since firmware only comes with system updates there. Repairs go through the recovery stick ("Repair SteamOS").

## Changing or adding texts

In the code every text is written in German inside `T '...'`. The English version is in the `$enPaare` table at the top of `Wartung.ps1` (one line per text: `'Deutsch', 'English'`). If a line is missing, the German text is shown.

## Similar programs

- [Win11Debloat](https://github.com/Raphire/Win11Debloat): built in here (module "Debloat Windows").
- [WinUtil (Chris Titus Tech)](https://github.com/ChrisTitusTech/winutil): install programs, tweaks, fixes, updates.
- [Windows-Maintenance-Tool](https://github.com/ios12checker/Windows-Maintenance-Tool): updates across many package sources, maintenance.
- [Driver Store Explorer](https://github.com/lostindark/DriverStoreExplorer): graphical tool for the driver store, can select and delete old drivers.

This script combines maintenance, driver care, checks and reports in one menu, without installation, also from a USB stick.

## Credits

Written by **SlayerOfTime154** together with **Claude**, an AI assistant by Anthropic. Commits Claude worked on are marked with `Co-Authored-By: Claude`.

## License

Own code: MIT license, see `LICENSE`. The embedded Win11Debloat keeps its own MIT license, see `THIRD_PARTY_NOTICES.md`.

The change log is in the German section below.

---

# PC Maintenance (Deutsch)

Modulare PC-Wartung mit Menü, auf Deutsch oder Englisch, für **Windows 10/11** und **Linux**.

- **Windows** (`Wartung.ps1`, PowerShell): Wiederherstellungspunkt, Treiber aufräumen und sichern, Windows- und Treiber-Updates, Programme per winget, Office-Update, Defender, Aufräumen, Laufwerks- und Systemprüfung, Berichte, Hardware-Inventar, Win11Debloat und Neustart-Optionen (abgesicherter Modus, UEFI/BIOS).
- **Linux** (`linux/`, Python 3): dieselben Ideen für praktisch jede Distribution: Debian, Ubuntu, Mint, Fedora, RHEL/Alma/Rocky, openSUSE, Arch, Manjaro, EndeavourOS, Alpine, Void, Solus, Fedora Silverblue/Kinoite/Bazzite, openSUSE MicroOS/Aeon, SteamOS (Steam Deck, Steam Machine oder eigener PC); NixOS und Gentoo im Anzeige-Modus. Siehe [Linux-Version](#linux-version-1).

## Dateien

| Datei | Zweck |
|---|---|
| `Start-Wartung.bat` | Doppelklick-Starter. Startet `Wartung.ps1` und reicht alle Parameter durch. |
| `Wartung.ps1` | Das eigentliche Skript. Fordert Administratorrechte selbst an. |
| `THIRD_PARTY_NOTICES.md` | Lizenz des eingebetteten Win11Debloat-Pakets. |
| `linux/pc_maintenance.py` | Linux-Version (Python 3.6+, keine zusätzlichen Pakete). |
| `linux/start-pc-maintenance.sh` | Starter für die Linux-Version. |

## Benutzung

1. Beide Dateien in denselben Ordner legen (z. B. auf einen USB-Stick).
2. `Start-Wartung.bat` doppelklicken und die Administrator-Abfrage bestätigen.
3. Beim ersten Start erscheint eine Info-Seite, wie alles funktioniert. Später jederzeit mit `H` im Menü.
4. Im Menü Nummern eingeben (z. B. `3,6,11`), `S` für den Standardlauf, `E` für Einstellungen.

### Sprache

Das Skript nimmt automatisch die Sprache von Windows: deutsches Windows → Deutsch, jede andere Sprache → Englisch. Ändern lässt sich das im Menü unter `E` (Punkt 4) oder beim Start:

```bat
Start-Wartung.bat -Sprache en
```

Die Sprache wird auch an das Fenster von Win11Debloat weitergegeben (dessen Konsolenmenü ist immer Englisch).

### Beispiele ohne Menü

```bat
Start-Wartung.bat -Module Treiber,Winget
Start-Wartung.bat -NurAnzeigen
Start-Wartung.bat -Unbeaufsichtigt
Start-Wartung.bat -AufgabeEinrichten -MitZeitplan
Start-Wartung.bat -Startmodus Firmware
Start-Wartung.bat -SelbstUpdate
Start-Wartung.bat -ComputerName PC1,PC2
```

`-ComputerName` fragt den Status anderer Windows-PCs nur lesend ab (dort muss PowerShell-Remoting an sein: `Enable-PSRemoting`). Alle Parameter mit Beschreibung stehen im Kopfkommentar von `Wartung.ps1` (oder `Get-Help .\Wartung.ps1 -Full`).

Protokolle und Einstellungen liegen unter `Dokumente\Wartung-Logs`, Treiber-Sicherungen unter `Dokumente\Wartung-Backups` (änderbar unter [E] > 6).

### Selbst-Update

`U` im Menü (oder `-SelbstUpdate`) sucht auf GitHub nach einer neueren Version von `Wartung.ps1` und `Start-Wartung.bat` und installiert sie nach Rückfrage. Bevor die alte Datei ersetzt wird, wird die neue geprüft (vollständiger Download, Versionsnummer, PowerShell-Syntax, Prüfsumme des eingebetteten Win11Debloat-Pakets); schlägt eine Prüfung fehl, bleibt alles, wie es war. Die alte Datei bleibt als `Wartung.ps1.bak` erhalten. Einmal am Tag schaut das Menü still nach und zeigt eine Zeile, wenn es etwas Neues gibt (abschaltbar unter `E`, Punkt 5). In einem Git-Klon verweist es nur auf `git pull`. Versionen vor 2026-12-17.2 haben noch kein Selbst-Update: einmal von Hand neu herunterladen.

## Module

`*` = gehört zum Standardlauf (`S`). `Komplett` (`K`) startet alles außer den als „interaktiv“ markierten Modulen.

| Modul (`-Module`-Name) | Was es macht |
|---|---|
| Wiederherstellungspunkt (`Restore`) * | Legt zuerst einen Wiederherstellungspunkt an |
| Treiber-Sicherung (`TreiberBackup`) | Exportiert alle Fremdtreiber |
| Treiber aufräumen (`Treiber`) * | Entfernt Treiberpakete ohne Gerät, fragt bei Paketen nicht angeschlossener Geräte nach, entfernt auf Wunsch Geister-Geräte (mit Sicherung) |
| Treiber-Updates (`TreiberUpdate`) * | Neue Treiber über Windows Update |
| Treiber-Inventur (`TreiberInventur`) | Bericht mit Geräten und Paketen in 5 Abschnitten, als TXT + CSV in `Dokumente\Wartung-Logs` (nur Anzeige) |
| Problemgeräte (`Problemgeraete`), interaktiv | Angeschlossene Geräte mit Fehler: auswählen, sichern, Gerät samt Treiberpaket entfernen |
| Windows-Updates (`WinUpdate`) | Software-Updates über Windows Update |
| Windows Update reparieren (`WUReparatur`), interaktiv | Stoppt die Update-Dienste, benennt den Update-Cache (`SoftwareDistribution`, `catroot2`) in `.old` um und startet die Dienste wieder |
| Programme (`Winget`) * | Aktualisiert Programme und Store-Apps per winget, dazu Chocolatey und Scoop, falls installiert |
| Microsoft 365 / Office (`Office`) * | Stößt das Office-Update an |
| Defender (`Defender`) | Signaturen + Schnellscan |
| Sicherheits-Check (`Sicherheit`) * | Ampel für Firewall, UAC, BitLocker, Defender, Secure Boot, TPM, SMB1 (nur lesen) |
| Aufräumen (`Aufraeumen`) | Temp-Dateien, Komponentenspeicher, Papierkorb |
| Browser-Cache (`Browser`) | Leert den Cache von Edge, Chrome, Brave, Firefox; fragt, bevor ein laufender Browser geschlossen wird |
| Archiv-Pflege (`Archiv`) | Löscht alte Logs und Treiber-Sicherungen |
| Warnungen (`Warnungen`) * | Speicherplatz, Datenträger, Neustart, Wartungs-Alter |
| Bericht exportieren (`Export`) | Status als HTML + JSON, mit Sicherheits-Check und Verlauf |
| Support-Paket (`Supportpaket`) | ZIP mit Logs, Bericht, Systeminfo, Programmliste und Fehlerereignissen für jemanden, der dir hilft |
| Systemdateien (`Integritaet`) | DISM + SFC |
| Laufwerke (`Laufwerke`) | Health/SMART, Belegung, chkdsk, TRIM |
| Größte Ordner (`GrosseOrdner`) | Zeigt, was das Systemlaufwerk belegt (nur Anzeige) |
| Netzwerk (`Netzwerk`) | DNS leeren, Test, Prüfung der Netzwerkbrücke (RSC/LSO), optional Reset (bei fester IP oder Netzwerkbrücke mit zweiter Rückfrage) |
| Systembericht (`Bericht`) | Uptime, RAM, Autostart, Fehler, Abstürze |
| Autostart prüfen (`Autostart`) | Markiert Autostart-Einträge mit fehlender Datei oder ungültiger Signatur (nur Anzeige) |
| Hardware-Inventar (`Inventar`) | Board, BIOS, CPU, RAM, GPU, TPM |
| Akku-Bericht (`Akku`) | Akku-Zustand (Nennkapazität gegen aktuelle Kapazität) und der Windows-Akkubericht (nur Laptops) |
| Speichertest (`Speichertest`), interaktiv | Öffnet die Windows-Speicherdiagnose |
| Windows entrümpeln (`Debloat`), interaktiv | Win11Debloat (Version 2026.12.28-r2, eingebettet): Fenster, Konsolenmenü, Standardprofil, leichtes Profil, Gaming-Profil (Datenschutz, Werbung und KI aus; Xbox, Game Bar, Store und Treiber bleiben), letzte Auswahl wiederholen, Status anzeigen, einzelne Einstellungen zurücknehmen |
| Neustart-Optionen (`Startoptionen`), interaktiv | Abgesicherter Modus, UEFI/BIOS, erweiterte Startoptionen, einmalig anderes System starten (z. B. SteamOS auf einer zweiten SSD) |
| Datenschutz-Check (`DebloatStatus`) | Zeigt, welche Win11Debloat-Einstellungen (Telemetrie, Werbung, Copilot, Recall, Bing, Edge, ...) laut Registry aktiv sind und welche Standard-Werbe-Apps installiert sind (nur Anzeige; auch im HTML-Bericht) |

Jeder Lauf (außer mit `-NurAnzeigen`) wird in `Dokumente\Wartung-Logs\verlauf.json` gespeichert (die letzten 50). Die Zusammenfassung vergleicht freien Platz und Hinweise mit dem vorigen Lauf, der HTML-Bericht zeigt die letzten 10 Läufe.

## Wichtig

- Browser-Cache und Akku-Bericht gelten für das Windows-Konto, mit dem die Administrator-Abfrage bestätigt wurde. Wird dort ein anderes Administratorkonto eingetippt, wird dessen Browser-Cache geleert.
- Den Teil ab der Zeile `###DEBLOAT-PAKET` am Ende von `Wartung.ps1` nicht verändern. Er wird beim Entpacken per SHA-256 geprüft.
- `Wartung.ps1` nur als UTF-8 mit BOM speichern, sonst zeigt Windows PowerShell 5.1 die Umlaute falsch an.
- Zum Herunterladen von GitHub: grüner Button **Code** > **Download ZIP**, dann ZIP entpacken. Windows markiert heruntergeladene Dateien eventuell als „aus dem Internet“: Rechtsklick auf die ZIP > Eigenschaften > **Zulassen** anhaken, dann erst entpacken.

## Linux-Version

`linux/pc_maintenance.py` ist ein eigenes Programm für Linux mit demselben Menü, denselben zwei Sprachen, HTML/JSON-Bericht, Verlauf und Support-Paket. Es braucht nur Python 3.6 oder neuer (auf fast jeder Distribution schon installiert) und keine zusätzlichen Pakete. Es ist für Linux allgemein geschrieben, nicht für eine bestimmte Distribution: Das Paketsystem erkennt es selbst.

| Paketsystem | Distributionen (Beispiele) | Updates |
|---|---|---|
| apt | Debian, Ubuntu, Linux Mint, Pop!_OS, Zorin, elementary, Kali, Raspberry Pi OS | installiert |
| dnf / yum | Fedora, RHEL, AlmaLinux, Rocky, CentOS Stream, Nobara | installiert |
| zypper | openSUSE Leap und Tumbleweed, SLES | installiert |
| pacman | Arch, Manjaro, EndeavourOS, Garuda, CachyOS | installiert |
| apk | Alpine, postmarketOS | installiert |
| xbps | Void Linux | installiert |
| eopkg | Solus | installiert |
| rpm-ostree | Fedora Silverblue, Kinoite, Bazzite, Aurora, Bluefin | bereitet ein neues Systemabbild vor, aktiv nach Neustart |
| transactional-update | openSUSE MicroOS, Aeon, Kalpa | bereitet einen neuen Snapshot vor, aktiv nach Neustart |
| nix | NixOS | zeigt den Befehl (das System wird über seine Konfiguration geändert) |
| portage | Gentoo | zeigt den Befehl (Updates werden kompiliert und brauchen Entscheidungen) |
| steamos-update | SteamOS 3 (Steam Deck, Steam Machine, PC) | installiert nach Rückfrage, wie Einstellungen > System in Steam; aktiv nach Neustart |

Es läuft auch ohne systemd (Alpine, Void, Devuan, Artix, Gentoo mit OpenRC): Kernel-Meldungen aus `dmesg` statt Journal, Dienste aus OpenRC oder runit, monatlicher Lauf über cron. Administratorrechte kommen über `sudo` oder `doas`.

```bash
sh linux/start-pc-maintenance.sh             # Menü
sh linux/start-pc-maintenance.sh --dry-run   # nur prüfen, nichts ändern
sh linux/start-pc-maintenance.sh --list      # Module auflisten
sh linux/start-pc-maintenance.sh -m Updates Sicherheit
```

Administratorrechte fordert es selbst an (sudo oder doas). Immer mit `sh ...` starten (das klappt auch vom USB-Stick, wo Dateien nicht als ausführbar markiert werden können).

| Modul (`-m`-Name) | Was es macht |
|---|---|
| Snapshot (`Snapshot`) * | Timeshift- oder Snapper-Snapshot vor Änderungen (falls installiert) |
| Systemupdates (`Updates`) * | Alle Pakete über das Paketsystem der Distribution (Tabelle oben) |
| Apps (`Apps`) * | Flatpak- und Snap-Apps |
| Firmware-Updates (`Firmware`) * | BIOS-/Geräte-Firmware über fwupd, Installation nur nach Rückfrage |
| Alte Pakete und Kernel (`Pakete`) * | Überflüssige Pakete und alte Kernel (apt, dnf, Void mit vkpurge); bei Arch, Void und Solus verwaiste Pakete nach Rückfrage |
| Treiber und Firmware (`Treiber`) * | Geräte ohne Treiber, fehlende Firmware, DKMS-Module, die für den laufenden Kernel fehlen oder von entfernten Kerneln übrig sind, `ubuntu-drivers`/`mhwd` falls vorhanden; entfernt übrig gebliebene Modul-Ordner entfernter Kernel (vorher Sicherung als tar.gz; nur wo das Paketsystem es bestätigen kann: apt, dnf, zypper, pacman) |
| Treiber-Inventur (`TreiberInventur`) | Bericht: Geräte ohne Treiber, fehlende Firmware, Modul-Ordner, DKMS, Geräte mit Treiber, Module außerhalb des Kernels (nur Anzeige) |
| Paketverwaltung reparieren (`Reparatur`), interaktiv | Halb fertige Installationen, alte Sperre, Cache, Paketdatenbank (je nach Paketsystem) |
| Virenscan (`Virenscan`) | ClamAV, falls installiert: Signaturen aktualisieren, Downloads und `/tmp` prüfen, löscht nichts |
| Sicherheits-Check (`Sicherheit`) * | Firewall, Secure Boot, Verschlüsselung, TPM, automatische Updates, SSH-Server, AppArmor/SELinux |
| Aufräumen (`Aufraeumen`) | Paket-Cache, Journal älter als 4 Wochen, alte Snap-Versionen, unbenutzte Flatpak-Laufzeiten, Vorschaubilder, Papierkorb (fragt) |
| Browser-Cache (`Browser`) | Firefox, Chrome, Chromium, Edge, Brave, Vivaldi, LibreWolf (auch Flatpak-/Snap-Versionen) |
| Archiv-Pflege (`Archiv`) | Löscht alte Logs |
| Warnungen (`Warnungen`) * | Freier Platz, SMART, Neustart nötig, fehlgeschlagene Dienste, Wartungs-Alter |
| Bericht exportieren (`Export`) | HTML + JSON, mit Sicherheits-Check und Verlauf |
| Support-Paket (`Supportpaket`) | ZIP mit Logs, Bericht, Systeminfo, Paketliste, Fehlermeldungen |
| Systemdateien prüfen (`Integritaet`) | Vergleicht installierte Dateien mit den Prüfsummen der Pakete (`dpkg --verify`/`debsums`, `rpm -Va`, `pacman -Qkk`, `apk audit`, `xbps-pkgdb`, `nix-store --verify`); nur lesen |
| Laufwerke (`Laufwerke`) | SMART, Belegung, Btrfs-Fehlerzähler, TRIM |
| Größte Ordner (`GrosseOrdner`) | Was belegt `/` (nur Anzeige) |
| Netzwerk (`Netzwerk`) | Verbindung, DNS, optional NetworkManager neu starten |
| Systembericht (`Bericht`) | RAM, Last, fehlgeschlagene Dienste, Speicher voll, Hardwarefehler, Fehlerquellen |
| Autostart prüfen (`Autostart`) | Autostart-Einträge mit fehlendem Programm oder nicht aus einem Paket, aktivierte Dienste |
| Hardware-Inventar (`Inventar`) | Gerät, BIOS, CPU, RAM-Riegel, GPU, Datenträger |
| Akku-Bericht (`Akku`) | Nennkapazität gegen aktuelle Kapazität, Ladezyklen (Laptops) |
| Speichertest (`Speichertest`), interaktiv | Memtest86+ im Startmenü oder Kurztest mit memtester |
| Neustart-Optionen (`Startoptionen`), interaktiv | Neustart in die UEFI/BIOS-Einstellungen, normaler Neustart, einmalig in ein anderes System (z. B. Windows auf der anderen SSD) |

Zusätzliche Werkzeuge werden benutzt, wenn sie installiert sind; sonst nennt das Programm das Paket zum Nachinstallieren: `smartmontools`, `fwupd`, `timeshift`, `dmidecode`, `pciutils`, `memtester`, `clamav`.

- Selbst-Update: `U` im Menü oder `--self-update` (mit `--dry-run` nur prüfen). Die neue Datei wird vorher geprüft (vollständiger Download, Versionsnummer, Python-Syntax); die alte bleibt als `pc_maintenance.py.bak`. Einmal am Tag schaut das Menü still nach (abschaltbar unter `E`). In einem Git-Klon verweist es nur auf `git pull`.
- Andere Linux-PCs per SSH, nur lesend: `sh linux/start-pc-maintenance.sh --remote benutzer@pc2 pc3`. Zeigt freien Platz, Datenträger und Warnungen und speichert je PC einen HTML/JSON-Bericht. Auf dem Ziel-PC braucht es nur einen laufenden SSH-Server und `python3`; dort wird nichts abgelegt oder geändert (das Programm läuft über die SSH-Verbindung nur im Arbeitsspeicher). Anmeldung wie gewohnt per SSH-Schlüssel oder Passwort.
- Monatlicher Lauf ohne Rückfragen: `sh linux/start-pc-maintenance.sh --install-timer` (systemd-Timer, ohne systemd cron in `/etc/cron.monthly` bzw. `/etc/periodic/monthly`; entfernen mit `--remove-timer`).
- Eintrag im Anwendungsmenü: `sh linux/start-pc-maintenance.sh --install-shortcut`.
- Daten, Einstellungen, Logs und Verlauf: `~/.local/share/pc-maintenance`. Berichte: `~/Dokumente/PC-Maintenance-Reports` (neben dem Skript, wenn es vom USB-Stick läuft).
- `--dry-run` lädt trotzdem die Paketlisten neu (z. B. `apt-get update`), damit verfügbare Updates angezeigt werden können. Installiert oder gelöscht wird nichts.
- Fehlt Python 3, zeigt der Starter den Installationsbefehl für die gängigen Distributionen.

### SteamOS (Steam Deck, Steam Machine oder PC)

1. In den Desktop-Modus wechseln (Steam-Taste > Ein/Aus > Zum Desktop wechseln).
2. Einmalig ein Passwort für deinen Benutzer (auf dem Steam Deck: `deck`) setzen, falls noch nicht geschehen: Konsole öffnen und `passwd` eingeben. Ohne Passwort funktioniert `sudo` nicht.
3. ZIP von GitHub herunterladen, entpacken, dann in der Konsole: `sh ~/Downloads/PC-Wartung-main/linux/start-pc-maintenance.sh`
4. Optional: `--install-shortcut` legt „PC Maintenance“ ins Anwendungsmenü.

SteamOS ist ein schreibgeschütztes Systemabbild, das Valve als Ganzes austauscht. Das Programm fasst dort deshalb kein pacman an: Systemupdates laufen über `steamos-update` (dasselbe wie in Steam), Apps über Flatpak. Es zeigt außerdem an, ob der Schreibschutz (`steamos-readonly`) an ist.

### SteamOS auf dem eigenen PC (zweite SSD, Dual-Boot mit Windows)

Stand beim Schreiben (Valve-FAQ, Dezember 2026): SteamOS für eigene PCs ist eine **Beta**. Valve unterstützt nur **AMD-Grafik**, NVIDIA noch nicht. Mit NVIDIA-Karte ist Bazzite die bessere Wahl (wird von diesem Programm ebenfalls unterstützt). Vor dem Start die aktuelle FAQ von Valve lesen.

1. Das SteamOS-Wiederherstellungsabbild für „Deck/Machine/PC“ bei Valve herunterladen (store.steampowered.com/steamos) und auf einen USB-Stick schreiben (unter Windows z. B. mit Rufus).
2. Im UEFI/BIOS **Secure Boot ausschalten**; mit Secure Boot startet SteamOS nicht. Achtung: Manche Spiele mit Anti-Cheat unter Windows verlangen Secure Boot.
3. **Wichtig:** Die Installer-Option „Wipe Device & Install SteamOS“ löscht das Ziellaufwerk komplett. Zur Sicherheit **die Windows-SSD während der Installation abstecken** und danach wieder anschließen.
4. Danach wählst du das System über das Bootmenü der Hauptplatine (oft F8, F11 oder F12) oder mit diesem Programm: Windows `Startoptionen` > [9], Linux/SteamOS `Startoptionen` > [3]. Das startet einmalig ins andere System; der nächste Start ist wieder der Standard.
5. Geht die Uhr in Windows nach SteamOS eine oder mehrere Stunden falsch: Linux führt die Hardware-Uhr in UTC, Windows in Ortszeit. Einmalig in Windows als Administrator: `reg add HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f`

Unter SteamOS meldet das Programm eine NVIDIA-Karte, zeigt Secure Boot „aus“ als erwartet an und verweist bei fehlender Firmware auf Valves SteamOS-Fehlerliste, weil Firmware dort nur mit den Systemupdates kommt. Reparieren geht über den Wiederherstellungs-Stick („Repair SteamOS“).

## Texte ändern oder ergänzen

Im Code steht jeder Text auf Deutsch in `T '...'`. Die englische Fassung steht in der Tabelle `$enPaare` am Anfang von `Wartung.ps1` (eine Zeile pro Text: `'Deutsch', 'English'`). Fehlt eine Zeile, erscheint der deutsche Text.

## Treiber aufräumen: so wird entschieden

1. Alle Geräte, auch gerade nicht angeschlossene, werden ihrem Treiberpaket zugeordnet. Jeder Lauf beginnt mit einer frischen Inventur; `oemNN.inf`-Nummern werden nie gespeichert, weil Windows sie neu vergibt.
2. Jedes Paket eines Drittanbieters bekommt eine von drei Stufen:
   - **wird entfernt** (unbeaufsichtigt ohne Rückfrage, im Menü mit einer Frage): kein Gerät benutzt es (0/0);
   - **nur nach Rückfrage** (nur im Menü): nur nicht angeschlossene Geräte benutzen es (z. B. Handy oder Drucker);
   - **nie**: von einem angeschlossenen Gerät benutzt, Klasse `Extension` (Windows ordnet Erweiterungen keinem Gerät zu, obwohl sie aktiv sind; sie werden nur gemeldet), Microsoft-Pakete, Drucker-/Scanner-Treiber, die Ausnahmeliste und die neueste Version einer Treiberfamilie, die zu einem Gerät gehört.
3. Eine Treiberfamilie ist Anbieter + Klasse + Muster des INF-Namens (Ziffern zählen nicht). So sind AMD-Builds wie `u0206168.inf` und `amdwin-u0412345.inf` eine Familie.
4. Vor jedem Löschen muss eine Treiber-Sicherung vorliegen (Ordner wählbar unter [E] > 6, auch auf einem von der Wartung ausgenommenen Laufwerk). Ohne gültige Sicherung wird nichts gelöscht.
5. Gelöscht wird mit `pnputil /delete-driver` ohne `/uninstall` und ohne `/force`, Windows lehnt also Pakete ab, die noch gebraucht werden. Exit-Code 0 und 3010 gelten als Erfolg; der pnputil-Text wird nicht ausgewertet, weil er übersetzt ist.
6. Geister-Geräte (nicht angeschlossene USB-, HID-, Monitor-, Audio-Endpunkt-Einträge u. Ä.) werden nur nach Rückfrage oder mit `-GeisterEntfernen` entfernt. Windows-eigene Einträge (WAN-Miniport, MIDI, Volume-Snapshots, RRAS), Drucker und die Ausnahmeliste bleiben. Die Liste wird vorher als CSV gesichert.
7. Treiber-Datumsangaben erscheinen als JJJJ-MM-TT und dienen nur zur Info. Nach Alter wird nichts gelöscht.
8. Trockenlauf: `-NurAnzeigen` oder `-WhatIf`. Das Protokoll zeigt die Paketzahl vorher und nachher.

Ausnahmeliste ([E] > 6): Anbieter (Teil des Namens), Original-INF-Namen (`*` erlaubt) und Geräte-IDs (Teil, z. B. `VID_04E8`). Passende Pakete werden nie gelöscht.

Rückgängig: Sicherungs-ZIP entpacken, dann `pnputil /add-driver "<Ordner>\*.inf" /subdirs /install`. Taucht ein entferntes Problemgerät (z. B. eine Audio-Effekt-Komponente) nach dem Neustart wieder auf, hat meist eine Hersteller-App es neu installiert; diese App unter Einstellungen > Apps > Installierte Apps deinstallieren.

Das Modul **Treiber-Updates** zeigt zu jedem Update von Windows Update die installierte und die neue Version nebeneinander.

## Ähnliche Programme

- [Win11Debloat](https://github.com/Raphire/Win11Debloat): ist hier eingebaut (Modul „Windows entrümpeln“).
- [WinUtil (Chris Titus Tech)](https://github.com/ChrisTitusTech/winutil): Programme installieren, Tweaks, Reparaturen, Updates.
- [Windows-Maintenance-Tool](https://github.com/ios12checker/Windows-Maintenance-Tool): Updates über viele Paketquellen, Wartung.
- [Driver Store Explorer](https://github.com/lostindark/DriverStoreExplorer): grafisches Programm für den Treiberspeicher, kann alte Treiber markieren und löschen.

Dieses Skript bündelt Wartung, Treiber-Pflege, Prüfungen und Berichte in einem Menü, ohne Installation, auch vom USB-Stick.

## Entstehung

Geschrieben von **SlayerOfTime154** zusammen mit **Claude**, einem KI-Assistenten von Anthropic. Die Commits, an denen Claude mitgearbeitet hat, sind mit `Co-Authored-By: Claude` gekennzeichnet.

## Lizenz

Eigener Code: MIT-Lizenz, siehe `LICENSE`. Das eingebettete Win11Debloat steht unter seiner eigenen MIT-Lizenz, siehe `THIRD_PARTY_NOTICES.md`.

## Änderungen

**2027-01-01 (Version 2027-01-01.2: Netzwerkbrücke beim Reset)**
- Windows, Netzwerk: Der Reset von Winsock und TCP/IP entfernt auf einem getesteten PC auch die Netzwerkbrücke. Ist eine Brücke aktiv, nennt die Warnung nach „j“ das jetzt und sagt, dass die Brücke neu eingerichtet werden muss. Die zweite Frage kommt auch, wenn eine Brücke aktiv, aber keine feste IP eingetragen ist. Ohne Brücke und ohne feste IP bleibt es bei einer Frage.

**2027-01-01 (Version 2027-01-01.1: Rückfrage vor dem Netzwerk-Reset)**
- Windows, Netzwerk: Eine feste IP-Adresse wird vor der Reset-Frage nur noch als Info angezeigt (zählt nicht als Hinweis). Erst wenn der Reset von Winsock und TCP/IP mit „j“ bestätigt wird, kommt die Warnung, dass die feste IP und fest eingetragene DNS-Server wahrscheinlich gelöscht werden, und eine zweite Frage. Enter oder „n“ bricht ab („Nicht zurückgesetzt.“). Ohne feste IP bleibt es bei einer Frage.

**2026-12-31 (Version 2026-12-31.3: Netzwerkbrücke)**
- Windows, Netzwerk: Steckt ein Adapter in einer Netzwerkbrücke und sind RSC oder LSO an, meldet das Modul das und bietet an, beides auszuschalten. Die Kombination kann den Download stark bremsen. Ohne Brücke ändert sich nichts; mit „Nur anzeigen“ und unbeaufsichtigt wird nur gemeldet.
- Windows, Netzwerk: Vor dem Zurücksetzen von Winsock und TCP/IP wird gewarnt, wenn eine feste IP-Adresse eingetragen ist.

**2026-12-31 (Version 2026-12-31.2: Win11Debloat erweitert)**
- Win11Debloat auf Version 2026.12.28-r2 aktualisiert (offizielles Release, Prüfsumme gegen die veröffentlichte SHA256SUMS geprüft). Neu darin u. a.: Hintergrund-Apps, Edge-Schnellstart, Explorer-Vorladen, Sperrbildschirm, NumLock, Defender-Probenübermittlung und Benutzerinfo im Startmenü abschaltbar; korrigierte Rückgängig-Dateien; zuverlässigere Läufe ohne Fenster; vollständigere Wiederherstellung von Registry-Sicherungen; WhatsApp und Adobe Express in der App-Liste. Click to Do ist jetzt Teil von „Recall deaktivieren“.
- Windows entrümpeln: neue Punkte [5] Gaming-Profil, [6] Letzte Auswahl wiederholen, [7] Status anzeigen, [8] Einzelne Einstellungen zurücknehmen (mit Wiederherstellungspunkt; bei Telemetrie werden auch die Aufgaben in der Aufgabenplanung wieder eingeschaltet).
- Neues Modul Datenschutz-Check (`DebloatStatus`, nur Anzeige, auch unbeaufsichtigt). Der HTML-/JSON-Bericht enthält einen Abschnitt „Datenschutz, Werbung und KI“.

**2026-12-31 (Version 2026-12-31.1: Korrekturen nach dem ersten Lauf auf echtem Windows)**
- Windows, Treiber-Sicherung: Ein abgebrochener Export oder ein abgebrochenes Packen hinterlässt nur noch Dateien mit „_unfertig“ im Namen. ZIP-Sicherungen zählen nur, wenn sie sich öffnen lassen und .inf-Dateien enthalten. Unfertige oder beschädigte Sicherungen werden von der Archiv-Pflege entfernt und verdrängen keine guten mehr.
- Windows, Treiber aufräumen: Pakete, die Windows wegen Geister-Einträgen abgelehnt hat, werden nach dem Entfernen der Geister noch einmal versucht.
- Windows: Tabelle der alten Treiber zeigt jedes Paket nur einmal (mit Anzahl der Geräte) und das Datum als JJJJ-MM-TT.
- Windows: Autostart-Einträge erscheinen nicht mehr doppelt; Laufwerke zeigen fehlende Werte als „-“ statt leer oder 0 °C; Aufräumen meldet „weniger“ statt „-x MB mehr“; Kopfzeile ohne doppelten Doppelpunkt.

**2026-12-18 (Version 2026-12-18.1)**
- Kürzung aus Version 2026-12-17.5 zurückgenommen: Win11Debloat ist wieder in `Wartung.ps1` eingebettet und funktioniert ohne Internet. Inhaltlich gleich wie 2026-12-17.4; die neue Nummer sorgt dafür, dass auch Version .5 per `U` zurück aktualisieren kann.

**2026-12-17 (Version 2026-12-17.4: Treiber-Bereinigung überarbeitet)**
- Windows, Treiber aufräumen: Inventur aller Geräte inkl. nicht angeschlossener; Stufen „wird entfernt“ (Paket ohne Gerät), „nur nach Rückfrage“ (nur nicht angeschlossene Geräte) und „nie“ (in Benutzung, Extension, Microsoft, Drucker, Ausnahmeliste, neueste Version). Familien jetzt nach Anbieter + Klasse + Namensmuster (erkennt AMD-Builds). Exit-Code 3010 zählt als Erfolg, Paketzahl vorher/nachher im Protokoll.
- Windows: Sicherungsziel und Ausnahmeliste (Anbieter, INF-Namen, Geräte-IDs) unter [E] > 6. Ohne gültige Sicherung wird nichts gelöscht.
- Windows: Geister-Geräte zusätzlich Audio-Endpunkte, Windows-eigene Einträge ausgenommen, CSV-Sicherung vorher, Rückfrage im Menü.
- Windows, neue Module: Treiber-Inventur (Bericht in 5 Abschnitten, TXT + CSV) und Problemgeräte (Gerät samt Paket entfernen, nur im Menü). Hinweis, wenn ein entferntes Gerät zurückkommt.
- Windows: `-WhatIf` wirkt wie `-NurAnzeigen`. Treiber-Datum wird einheitlich gelesen (US-Format aus DISM/INF) und als JJJJ-MM-TT angezeigt.
- Linux: Reste entfernter Kernel unter `/usr/lib/modules` werden erkannt und nach Sicherung (tar.gz) entfernt, nur wenn das Paketsystem bestätigt, dass sie zu keinem Paket gehören; DKMS-Einträge für entfernte Kernel werden gemeldet. Neues Modul Treiber-Inventur.

**2026-12-17 (Version 2026-12-17.3: SteamOS auf eigenem PC, Dual-Boot)**
- Neu in beiden Versionen: Neustart-Optionen können einmalig in ein anderes installiertes System starten (Windows: `bcdedit /set {fwbootmgr} bootsequence`, Linux: `efibootmgr --bootnext`), z. B. SteamOS auf einer zweiten SSD.
- Linux unter SteamOS auf einem PC: Hinweis bei NVIDIA-Grafik, Secure Boot „aus“ gilt als erwartet, Firmware-Hinweis passend zu SteamOS, sudo-Hinweis mit dem echten Benutzernamen.
- README: Anleitung für SteamOS auf einer zweiten SSD mit Warnung vor dem Löschen der Windows-SSD.

**2026-12-17 (Version 2026-12-17.2: Selbst-Update, Fernabfrage, SteamOS)**
- Neu in beiden Versionen: Selbst-Update über `U` im Menü bzw. `-SelbstUpdate` / `--self-update`, mit Prüfung der neuen Datei und Sicherung der alten als `.bak`; tägliche stille Prüfung beim Start (abschaltbar). Versionsnummer steht jetzt in der Kopfzeile.
- Linux: Fernabfrage anderer Linux-PCs per SSH (`--remote`), nur lesend, mit HTML/JSON-Bericht je PC – das Gegenstück zu `-ComputerName` unter Windows.
- Linux: SteamOS 3 (Steam Deck) wird erkannt: Systemupdate über `steamos-update`, kein pacman, Anzeige des Schreibschutzes, Hinweis auf das `deck`-Passwort.

**2026-12-17 (Linux universell)**
- Linux-Version für alle gängigen Distributionen: zusätzlich apk (Alpine), xbps (Void), eopkg (Solus), rpm-ostree (Silverblue, Kinoite, Bazzite), transactional-update (MicroOS, Aeon); NixOS und Gentoo mit Befehlsanzeige.
- Läuft auch ohne systemd (dmesg, OpenRC/runit, cron) und mit doas statt sudo.
- Neue Module: Treiber und Firmware, Virenscan (ClamAV), Systemdateien prüfen. Browser-Cache zusätzlich für Vivaldi und LibreWolf.
- Meldet, wenn die Paketquellen nicht geladen werden konnten (z. B. ohne Internet).
- Getestet in Containern mit Debian 13, Fedora 45, openSUSE Tumbleweed, Arch Linux, Alpine 3.25 und Ubuntu 24.04; die übrigen Paketsysteme mit simulierten Ausgaben.

**2026-12-17 (Linux)**
- Neu: Linux-Version als Python-Programm im Ordner `linux/` (22 Module, Deutsch/Englisch, Bericht, Verlauf, Support-Paket, monatlicher systemd-Timer).

**2026-12-17 (Neue Module)**
- Neu: Sicherheits-Check (Ampel, auch im HTML-Bericht), Windows Update reparieren, Browser-Cache, Support-Paket, Größte Ordner, Autostart prüfen, Akku-Bericht, Speichertest.
- Programme: zusätzlich Chocolatey und Scoop, wenn installiert.
- Verlauf: jeder Lauf wird gespeichert; Zusammenfassung und HTML-Bericht vergleichen mit früheren Läufen.
- Die Modulnummern im Menü haben sich dadurch verschoben.

**2026-12-17 (Name)**
- Programmname jetzt „PC Maintenance“ (Menü, Info-Seite, Berichte, Desktop-Verknüpfung, Fenstertitel). README: Englisch zuerst, Deutsch darunter.
- Sprache wie bisher nach Windows. Datei- und Parameternamen bleiben gleich.

**2026-12-17**
- Treiber aufräumen: Übersicht je Treiberfamilie (Version, Datum, benutzendes Gerät, Entscheidung). Ältere Versionen, die ein Gerät benutzt, bleiben jetzt sicher erhalten, statt erst beim Löschen zu scheitern.
- Familien zusätzlich nach Anbieter getrennt; Versionen, die sich nicht vergleichen lassen, werden nicht angefasst.
- Neue Liste: benutzte Treiber älter als 3 Jahre.
- Treiber-Updates: installierte und neue Version nebeneinander.

**2026-12-15 (Prüfung)**
- Sprachwahl unter `E` und gespeicherte Sprache wirken jetzt wirklich (vorher galt immer nur die Windows-Sprache bzw. `-Sprache`).
- Wiederherstellungspunkt: meldet jetzt ehrlich, wenn Windows keinen neuen anlegt (Grenze 24 Stunden).
- Treiber-Sicherung: misslungene Sicherungen werden gelöscht und nie als „neueste Sicherung“ gezählt; ohne gültige Sicherung werden keine Treiber entfernt.
- Einstellungen und Berichte: Schreibfehler werden gemeldet statt „gespeichert“ anzuzeigen; eine unlesbare Einstellungsdatei wird gemeldet und als `.defekt` gesichert.
- chkdsk-Fehler, fehlgeschlagene Windows-Update-Abfragen und bcdedit-Fehler werden jetzt als Hinweis gemeldet. „Normal starten“ startet nur neu, wenn die Startflags wirklich entfernt sind.
- `-Startmodus` zusammen mit `-Unbeaufsichtigt` wartet nicht mehr auf Enter.
- Texte: „Option 8/5“ heißt jetzt „Neustart-Optionen, Punkt [8]/[5]“; Kopfhilfe präzisiert.

**2026-12-15**
- Deutsch und Englisch: automatisch nach Windows-Sprache, änderbar unter `E` oder mit `-Sprache de|en`.
- Info-Seite beim ersten Start, später mit `H` im Menü.
- Win11Debloat auf Version 2026.12.09 aktualisiert (offizielles Release, Prüfsumme geprüft). Die gewählte Sprache wird weitergegeben.
- Berichte (HTML) und Desktop-Verknüpfung in der gewählten Sprache.

**2026-12-08**
- Rechte-Anforderung: Pfade mit abschließendem `\` (z. B. `-BerichtOrdner E:\`) werden jetzt korrekt weitergegeben.
- `-ComputerName PC1,PC2` funktioniert jetzt auch nach der automatischen Rechte-Anforderung.
- Startoptionen: BCD-Werte `No` werden nicht mehr als „gesetzt“ bzw. „an“ angezeigt.
- Neustart-Hinweis „Neustart in 10 Sekunden“ erscheint erst nach der Bestätigung.
- `Start-Wartung.bat`: prüft, ob `Wartung.ps1` daneben liegt, und gibt den Exitcode weiter (nur wenn schon als Administrator gestartet; sonst startet das Skript sich mit Adminrechten neu und der Exitcode geht verloren).
