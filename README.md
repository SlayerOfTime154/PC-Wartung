# PC-Wartung

*English version below.*

Modulares Wartungsskript für Windows 10/11 mit Menü, auf Deutsch oder Englisch: Wiederherstellungspunkt, Treiber aufräumen und sichern, Windows- und Treiber-Updates, Programme per winget, Office-Update, Defender, Aufräumen, Laufwerks- und Systemprüfung, Berichte, Hardware-Inventar, Win11Debloat und Neustart-Optionen (abgesicherter Modus, UEFI/BIOS).

## Dateien

| Datei | Zweck |
|---|---|
| `Start-Wartung.bat` | Doppelklick-Starter. Startet `Wartung.ps1` und reicht alle Parameter durch. |
| `Wartung.ps1` | Das eigentliche Skript. Fordert Administratorrechte selbst an. |
| `THIRD_PARTY_NOTICES.md` | Lizenz des eingebetteten Win11Debloat-Pakets. |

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

Die Sprache wird auch an Win11Debloat weitergegeben.

### Beispiele ohne Menü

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

## Texte ändern oder ergänzen

Im Code steht jeder Text auf Deutsch in `T '...'`. Die englische Fassung steht in der Tabelle `$enPaare` am Anfang von `Wartung.ps1` (eine Zeile pro Text: `'Deutsch', 'English'`). Fehlt eine Zeile, erscheint der deutsche Text.

## Änderungen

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
- `Start-Wartung.bat`: prüft, ob `Wartung.ps1` daneben liegt, und gibt den Exitcode weiter.

---

# PC maintenance (English)

Modular maintenance script for Windows 10/11 with a menu, in German or English: restore point, driver cleanup and backup, Windows and driver updates, programs via winget, Office update, Defender, cleanup, drive and system checks, reports, hardware inventory, Win11Debloat and restart options (safe mode, UEFI/BIOS).

## How to use

1. Put both files (`Start-Wartung.bat`, `Wartung.ps1`) in the same folder, e.g. on a USB stick.
2. Double-click `Start-Wartung.bat` and confirm the administrator prompt.
3. On the first start an info page explains how everything works. Show it again any time with `H` in the menu.
4. In the menu enter numbers (e.g. `3,6,11`), `S` for the standard run, `E` for settings.

The language follows Windows (German Windows → German, anything else → English). Change it in the menu under `E` (item 4) or with `Start-Wartung.bat -Sprache de`. The language is also passed on to Win11Debloat.

Try it without changing anything first:

```bat
Start-Wartung.bat -NurAnzeigen
```

Parameter names are German (e.g. `-NurAnzeigen` = show only, `-Unbeaufsichtigt` = unattended); all are described in the header of `Wartung.ps1`.

Do not edit anything below the `###DEBLOAT-PAKET` line at the end of `Wartung.ps1`; it is verified by SHA-256.
