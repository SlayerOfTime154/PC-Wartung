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

Die Sprache wird auch an das Fenster von Win11Debloat weitergegeben (dessen Konsolenmenü ist immer Englisch).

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

## Treiber aufräumen: so wird entschieden

1. Alle Treiberpakete von Drittanbietern werden gelesen und den Geräten zugeordnet, die sie gerade benutzen.
2. Pakete mit gleichem Original-INF, gleicher Klasse und gleichem Anbieter bilden eine Familie. Die höchste Version bleibt immer.
3. Eine ältere Version wird nur entfernt, wenn **kein Gerät** sie benutzt, sie **kein Drucker-/Scanner-Treiber** ist und sich die Versionsnummern sauber vergleichen lassen.
4. Vor dem Entfernen wird eine Treiber-Sicherung angelegt. Gelöscht wird ohne `/force`, Windows verweigert also das Löschen, wenn ein Paket doch noch gebraucht wird.
5. Zusätzlich listet das Modul benutzte Treiber auf, die älter als 3 Jahre sind (nur zur Info, nichts wird geändert).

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

---

# PC maintenance (English)

Modular maintenance script for Windows 10/11 with a menu, in German or English: restore point, driver cleanup and backup, Windows and driver updates, programs via winget, Office update, Defender, cleanup, drive and system checks, reports, hardware inventory, Win11Debloat and restart options (safe mode, UEFI/BIOS).

## How to use

1. Put both files (`Start-Wartung.bat`, `Wartung.ps1`) in the same folder, e.g. on a USB stick.
2. Double-click `Start-Wartung.bat` and confirm the administrator prompt.
3. On the first start an info page explains how everything works. Show it again any time with `H` in the menu.
4. In the menu enter numbers (e.g. `3,6,11`), `S` for the standard run, `E` for settings.

The language follows Windows (German Windows → German, anything else → English). Change it in the menu under `E` (item 4) or with `Start-Wartung.bat -Sprache de`. The language is also passed on to the Win11Debloat window (its console menu is always English).

Try it without changing anything first:

```bat
Start-Wartung.bat -NurAnzeigen
```

Parameter names are German (e.g. `-NurAnzeigen` = show only, `-Unbeaufsichtigt` = unattended); all are described in the header of `Wartung.ps1`.

Do not edit anything below the `###DEBLOAT-PAKET` line at the end of `Wartung.ps1`; it is verified by SHA-256.

License: MIT (see `LICENSE`). The embedded Win11Debloat keeps its own MIT license (see `THIRD_PARTY_NOTICES.md`).

Written by **SlayerOfTime154** together with **Claude**, an AI assistant by Anthropic.
