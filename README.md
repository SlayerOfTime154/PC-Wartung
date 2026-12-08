# PC-Wartung

Modulares Wartungsskript für Windows 10/11 mit Menü: Wiederherstellungspunkt, Treiber aufräumen und sichern, Windows- und Treiber-Updates, Programme per winget, Office-Update, Defender, Aufräumen, Laufwerks- und Systemprüfung, Berichte, Hardware-Inventar, Win11Debloat und Neustart-Optionen (abgesicherter Modus, UEFI/BIOS).

## Dateien

| Datei | Zweck |
|---|---|
| `Start-Wartung.bat` | Doppelklick-Starter. Startet `Wartung.ps1` und reicht alle Parameter durch. |
| `Wartung.ps1` | Das eigentliche Skript. Fordert Administratorrechte selbst an. |
| `THIRD_PARTY_NOTICES.md` | Lizenz des eingebetteten Win11Debloat-Pakets. |

## Benutzung

1. Beide Dateien in denselben Ordner legen (z. B. auf einen USB-Stick).
2. `Start-Wartung.bat` doppelklicken und die Administrator-Abfrage bestätigen.
3. Im Menü Nummern eingeben (z. B. `3,6,11`), `S` für den Standardlauf oder `E` für Einstellungen.

Beispiele ohne Menü:

```bat
Start-Wartung.bat -Module Treiber,Winget
Start-Wartung.bat -NurAnzeigen
Start-Wartung.bat -Unbeaufsichtigt
Start-Wartung.bat -AufgabeEinrichten -MitZeitplan
Start-Wartung.bat -Startmodus Firmware
```

Alle Parameter mit Beschreibung stehen im Kopfkommentar von `Wartung.ps1` (oder `Get-Help .\Wartung.ps1 -Full`).

Protokolle und Einstellungen liegen unter `Dokumente\Wartung-Logs`, Treiber-Sicherungen unter `Dokumente\Wartung-Backups`.

## Wichtig

- Den Teil ab der Zeile `###DEBLOAT-PAKET` am Ende von `Wartung.ps1` nicht verändern. Er wird beim Entpacken per SHA-256 geprüft.
- `Wartung.ps1` nur als UTF-8 mit BOM speichern, sonst zeigt Windows PowerShell 5.1 die Umlaute falsch an.
- Zum Herunterladen von GitHub: grüner Button **Code** > **Download ZIP**, dann ZIP entpacken. Windows markiert heruntergeladene Dateien eventuell als „aus dem Internet“: Rechtsklick auf die ZIP > Eigenschaften > **Zulassen** anhaken, dann erst entpacken.

## Änderungen

**2026-12-08**
- Rechte-Anforderung: Pfade mit abschließendem `\` (z. B. `-BerichtOrdner E:\`) werden jetzt korrekt weitergegeben.
- `-ComputerName PC1,PC2` funktioniert jetzt auch nach der automatischen Rechte-Anforderung (vorher kam die Liste als ein einziger Name an).
- Startoptionen: BCD-Werte `No` werden nicht mehr als „gesetzt“ bzw. „an“ angezeigt (Startprotokoll, Eingabeaufforderung, Zurücksetzen).
- Neustart-Hinweis „Neustart in 10 Sekunden“ erscheint erst nach der Bestätigung.
- `Start-Wartung.bat`: prüft, ob `Wartung.ps1` daneben liegt, und gibt den Exitcode weiter.
