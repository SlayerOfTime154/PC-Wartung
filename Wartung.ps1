<#
.SYNOPSIS
    PC Maintenance: modular Windows maintenance with a menu, in English or German. Without parameters the menu appears; -Module or -Unbeaufsichtigt run without it.
    PC Maintenance: modulare Windows-Wartung mit Menü, auf Englisch oder Deutsch. Ohne Parameter erscheint das Menü, mit -Module oder -Unbeaufsichtigt läuft es ohne.

.DESCRIPTION
    Module (* = Standardlauf):
      Restore*  TreiberBackup  Treiber*  TreiberUpdate*  TreiberInventur  Problemgeraete  WinUpdate  WUReparatur  Winget*  Office*  Defender  Sicherheit*
      Aufraeumen  Browser  Archiv  Warnungen*  Export  Supportpaket  Integritaet  Laufwerke  GrosseOrdner  Netzwerk  Bericht
      Autostart  Inventar  Akku  Speichertest  Debloat  Startoptionen
      (WUReparatur, Problemgeraete, Speichertest, Debloat und Startoptionen nur interaktiv)
    Verlauf: Jeder Lauf (außer -NurAnzeigen) speichert freien Platz und Hinweise in Dokumente\Wartung-Logs\verlauf.json;
    die Zusammenfassung vergleicht mit dem letzten Lauf, der HTML-Bericht zeigt die letzten 10 Läufe.
    Sprache: richtet sich nach der Windows-Anzeigesprache (Deutsch -> Deutsch, sonst Englisch). Ändern im Menü unter [E]
    oder mit -Sprache de / -Sprache en. Beim ersten Start im Menü erscheint eine Info-Seite, später jederzeit unter [H].
    Texte: Im Code steht der deutsche Text in T '...'; die englische Fassung steht in der Tabelle $enPaare (Abschnitt 0).
    Debloat = Win11Debloat (MIT-Lizenz, github.com/Raphire/Win11Debloat, Version 2026.12.09). Das offizielle Release-ZIP
    wird erst bei Bedarf von GitHub geladen (ohne Internet: Win11Debloat.zip neben diese Datei legen), per SHA-256
    geprüft, in einen Temp-Ordner entpackt und danach gelöscht.
    Die gewählte Sprache wird an das Win11Debloat-Fenster weitergegeben (dessen Konsolenmenü ist immer Englisch).
    Die Datei nur als UTF-8 mit BOM speichern.
    Komplett schließt Debloat und Startoptionen aus. Win11Debloat legt seine Sicherungen unter %LOCALAPPDATA%\Win11Debloat ab.
    Neues Modul = eine Zeile in der Modulliste + eine Funktion "Modul-<Id>" (+ englische Texte in $enPaare).
    Dauerhafte Einstellungen (Sprache, ausgenommene Laufwerke, Aufbewahrung, Berichtsordner, letzter Lauf): Dokumente\Wartung-Logs\einstellungen.json
    Archiv-Pflege: Bei jedem Lauf (außer -NurAnzeigen) werden alte Logs (Standard: älter als 30 Tage, die 3 neuesten bleiben)
    und alte Treiber-Sicherungen (Standard: max. 2, höchstens 90 Tage alt, die neueste bleibt immer) automatisch gelöscht.
    Treiber-Sicherungen werden nur neu angelegt, wenn sich der Treiberbestand seit der letzten Sicherung geändert hat.

.PARAMETER Module
    Module ohne Menü, z. B. -Module Treiber,Winget. Zusätzlich: Standard, Komplett.
.PARAMETER Sprache
    Sprache der Ausgabe: de oder en. Ohne Angabe: gespeicherte Einstellung, sonst Windows-Anzeigesprache.
    Output language: de or en. Default: saved setting, otherwise the Windows display language.
.PARAMETER LaufwerkeAusschliessen
    Laufwerke, die in diesem Lauf nicht angefasst werden (kein chkdsk/TRIM/Defrag/Temp/Papierkorb), z. B. E,F.
    Dauerhaft einstellbar im Menü unter [E].
.PARAMETER Startmodus
    Startet direkt (ohne Menü, nur interaktiv) neu in: SafeMinimal (nur Windows-Standardtreiber), SafeNetzwerk,
    SafeEingabe (mit Eingabeaufforderung), Firmware (UEFI/BIOS-Setup), Erweitert (Windows-RE-Startoptionen)
    oder Normal (Startflags entfernen). Beispiel: Start-Wartung.bat -Startmodus Firmware
.PARAMETER NurAnzeigen
    Nur prüfen und berichten, nichts ändern oder installieren (Trockenlauf). -WhatIf wirkt genauso.
.PARAMETER ComputerName
    Fernabfrage (nur lesen, ändert nichts): Status von anderen PCs holen und als Bericht speichern, z. B. -ComputerName PC1,PC2.
    Voraussetzung: PowerShell-Remoting auf dem Ziel (dort einmalig: Enable-PSRemoting) und Administratorrechte.
.PARAMETER BerichtOrdner
    Zielordner für Berichte (HTML + JSON je PC). Standard: Wartung-Berichte neben dem Skript, wenn es von einem USB-Stick läuft,
    sonst in Dokumente. Dauerhaft einstellbar im Menü unter [E].
.PARAMETER BackupErzwingen
    Legt die Treiber-Sicherung auch dann neu an, wenn sich der Treiberbestand seit der letzten Sicherung nicht geändert hat.
.PARAMETER GeisterEntfernen
    Im Modul Treiber nicht angeschlossene Geräte-Einträge ohne Rückfrage entfernen (auch mit -Unbeaufsichtigt). Nur Klassen
    wie USB, HID, Monitor, Audio-Endpunkt; Windows-eigene Einträge, Drucker und die Ausnahmeliste bleiben. Die Liste wird
    vorher als CSV im Log-Ordner gesichert. Ohne den Schalter fragt das Modul im Menü nach.
.PARAMETER Unbeaufsichtigt
    Keine Rückfragen, kein automatischer Neustart. Ohne -Module läuft der Standardlauf.
.PARAMETER AufgabeEinrichten
    Legt einmalig eine Aufgabe mit höchsten Rechten und eine Desktop-Verknüpfung an. Die Aufgabe startet unbeaufsichtigt
    den Standardlauf, oder die mit -Module angegebenen Module. Weitere Parameter (z. B. -Sprache) werden nicht übernommen.
.PARAMETER MitZeitplan
    Zusammen mit -AufgabeEinrichten: zusätzlich automatisch alle 4 Wochen.
.PARAMETER SelbstUpdate
    Prüft auf GitHub (SlayerOfTime154/PC-Wartung), ob es eine neuere Version gibt, und installiert sie nach Rückfrage
    (mit -Unbeaufsichtigt ohne Rückfrage). Die alte Datei bleibt als Wartung.ps1.bak erhalten. Mit -NurAnzeigen nur prüfen.
    Im Menü: [U]. Einmal am Tag wird beim Start des Menüs still geprüft (abschaltbar unter [E]).
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$Module,
    [ValidateSet('de', 'en')][string]$Sprache,
    [string[]]$LaufwerkeAusschliessen,
    [string[]]$ComputerName,
    [string]$BerichtOrdner,
    [ValidateSet('SafeMinimal', 'SafeNetzwerk', 'SafeEingabe', 'Firmware', 'Erweitert', 'Normal')][string]$Startmodus,
    [switch]$NurAnzeigen,
    [switch]$GeisterEntfernen,
    [switch]$BackupErzwingen,
    [switch]$Unbeaufsichtigt,
    [switch]$AufgabeEinrichten,
    [switch]$MitZeitplan,
    [switch]$SelbstUpdate
)

# -WhatIf wirkt wie -NurAnzeigen (Trockenlauf). Danach aus, damit Protokoll und Bericht trotzdem geschrieben werden.
if ($WhatIfPreference) { $NurAnzeigen = [switch]$true; $WhatIfPreference = $false }

# Versionsstand dieser Datei (Datum.Nummer). Das Selbst-Update vergleicht ihn mit der Fassung auf GitHub.
$script:Version = '2026-12-17.5'
$script:RepoRoh = 'https://raw.githubusercontent.com/SlayerOfTime154/PC-Wartung/main/'

$ErrorActionPreference = 'Continue'

# ---------------------------------------------------------------
# 0. Sprache: Deutsch steht direkt im Code (T 'Text'), Englisch in dieser Tabelle.
#    Neuer Text = im Code T 'Deutscher Text' schreiben und hier eine Zeile 'Deutscher Text', 'English text' ergänzen.
#    Fehlt eine Zeile, erscheint der deutsche Text. Platzhalter wie {0} müssen in beiden Fassungen gleich vorkommen.
# ---------------------------------------------------------------
$enPaare = @(
    # Selbst-Update (2026-12-17)
    'Selbst-Update', 'Self-update'
    'Datei zu klein (Download unvollständig?).', 'File too small (download incomplete?).'
    'Kennung UTF-8 mit BOM fehlt.', 'UTF-8 BOM marker missing.'
    'Versionsnummer in der Datei passt nicht.', 'Version number in the file does not match.'
    'Syntaxfehler in der neuen Datei: {0}', 'Syntax error in the new file: {0}'
    'Online-Version nicht abrufbar (Internet?): {0}', 'Online version not available (internet?): {0}'
    'Online-Version nicht erkennbar, nichts geändert.', 'Online version not recognizable, nothing changed.'
    'Installiert: {0}   Auf GitHub: {1}', 'Installed: {0}   On GitHub: {1}'
    'PC Maintenance ist aktuell.', 'PC Maintenance is up to date.'
    'Nur anzeigen: nichts installiert.', 'Display only: nothing installed.'
    'Dieser Ordner ist ein Git-Klon. Bitte dort mit "git pull" aktualisieren, damit Git nicht durcheinanderkommt.', 'This folder is a Git clone. Please update it there with "git pull" so Git does not get confused.'
    'Version {0} jetzt herunterladen und installieren?', 'Download and install version {0} now?'
    'Nicht aktualisiert.', 'Not updated.'
    'Lade herunter ...', 'Downloading ...'
    'Download fehlgeschlagen: {0}', 'Download failed: {0}'
    'Neue Datei abgelehnt, nichts geändert: {0}', 'New file rejected, nothing changed: {0}'
    'Installation fehlgeschlagen: {0}', 'Installation failed: {0}'
    'Version {0} installiert. Die alte Fassung liegt als {1}.', 'Version {0} installed. The old version is kept as {1}.'
    'PC Maintenance startet neu ...', 'PC Maintenance is restarting ...'
    '  Neue Version {0} verfügbar: [U] Update', '  New version {0} available: [U] update'
    '5) Einmal am Tag beim Start nach einer neuen Version schauen', '5) Look for a new version once a day at start'
    'Aktuell: {0}. J = ja, N = nein (Enter = unverändert)', 'Current: {0}. Y = yes, N = no (Enter = unchanged)'
    'nein', 'no'
    '[U] Nach neuer Version von PC Maintenance suchen und aktualisieren', '[U] Look for a new version of PC Maintenance and update'
    # Neue Module (2026-12-17)
    'Windows Update reparieren', 'Repair Windows Update'
    'Update-Dienste und Update-Cache zurücksetzen', 'Reset update services and update cache'
    'Programme, Store-Apps, Chocolatey/Scoop aktualisieren', 'Update programs, Store apps, Chocolatey/Scoop'
    'Sicherheits-Check', 'Security check'
    'Firewall, UAC, BitLocker, Defender, Secure Boot, TPM', 'Firewall, UAC, BitLocker, Defender, Secure Boot, TPM'
    'Browser-Cache', 'Browser cache'
    'Cache von Edge, Chrome, Brave, Firefox leeren', 'Clear cache of Edge, Chrome, Brave, Firefox'
    'Support-Paket', 'Support package'
    'Logs, Bericht, Systemdaten als ZIP für Helfer', 'Logs, report, system data as ZIP for helpers'
    'Größte Ordner', 'Largest folders'
    'Was belegt das Systemlaufwerk? (nur Anzeige)', 'What fills the system drive? (display only)'
    'Autostart prüfen', 'Check startup'
    'Fehlende Dateien und Signaturen', 'Missing files and signatures'
    'Akku-Bericht', 'Battery report'
    'Akku-Zustand und Windows-Akkubericht (Laptops)', 'Battery health and Windows battery report (laptops)'
    'Speichertest', 'Memory test'
    'Arbeitsspeicher mit Windows-Speicherdiagnose prüfen', 'Test RAM with Windows Memory Diagnostic'
    'Sicherheit', 'Security'
    'Bereich', 'Area'
    'Detail', 'Detail'
    'Verlauf (letzte Läufe)', 'History (recent runs)'
    'Zeit', 'Time'
    'Module', 'Modules'
    'Chocolatey meldet Code {0}.', 'Chocolatey reports code {0}.'
    'prüfen', 'check'
    'WARNUNG', 'WARNING'
    'Firewall', 'Firewall'
    'alle Profile an', 'all profiles on'
    'aus für: {0}', 'off for: {0}'
    'nicht abfragbar', 'cannot be read'
    'Benutzerkontensteuerung', 'User Account Control'
    'ausgeschaltet', 'turned off'
    'an, aber Administratoren werden nie gefragt', 'on, but administrators are never asked'
    'an ({0})', 'on ({0})'
    'aus (für Laptops empfohlen)', 'off (recommended for laptops)'
    'nicht verfügbar (z. B. Windows Home)', 'not available (e.g. Windows Home)'
    'passiv, ein anderer Virenscanner ist aktiv', 'passive, another antivirus is active'
    'Echtzeitschutz an', 'real-time protection on'
    'Echtzeitschutz aus', 'real-time protection off'
    'Defender-Signaturen', 'Defender signatures'
    '{0} Tage alt', '{0} days old'
    'nicht abfragbar (evtl. anderer Virenscanner)', 'cannot be read (another antivirus?)'
    'nicht abfragbar (Legacy-BIOS/CSM oder nicht unterstützt)', 'cannot be read (legacy BIOS/CSM or not supported)'
    'vorhanden und bereit', 'present and ready'
    'vorhanden, aber nicht bereit', 'present, but not ready'
    'nicht vorhanden oder im BIOS aus', 'not present or turned off in the BIOS'
    'SMB1-Protokoll', 'SMB1 protocol'
    'an (veraltet und unsicher)', 'on (outdated and insecure)'
    'Keine roten Punkte.', 'No red items.'
    '{0} rote Punkte. Einstellungen unter Windows-Sicherheit bzw. Systemsteuerung prüfen.', '{0} red items. Check the settings in Windows Security or Control Panel.'
    '{0}: {1:N0} MB', '{0}: {1:N0} MB'
    'Hilft, wenn Windows-Updates hängen oder immer wieder fehlschlagen. Installierte Updates bleiben erhalten; der Update-Verlauf in den Einstellungen ist danach leer.', 'Helps when Windows updates hang or keep failing. Installed updates stay; the update history in Settings will be empty afterwards.'
    'Windows Update jetzt zurücksetzen?', 'Reset Windows Update now?'
    'Nicht zurückgesetzt.', 'Not reset.'
    'Dienst {0} ließ sich nicht stoppen: {1}', 'Service {0} could not be stopped: {1}'
    '{0} umbenannt in {1}', '{0} renamed to {1}'
    '{0} nicht umbenannt (evtl. ist ein Dienst wieder angelaufen): {1}', '{0} not renamed (a service may have started again): {1}'
    'Dienst {0} ließ sich nicht starten: {1}', 'Service {0} could not be started: {1}'
    'Windows Update zurückgesetzt. Nach dem Neustart erneut nach Updates suchen (Modul "Windows-Updates").', 'Windows Update has been reset. After the restart, check for updates again (module "Windows updates").'
    'Die .old-Ordner werden beim nächsten Zurücksetzen gelöscht und können auch von Hand gelöscht werden.', 'The .old folders are deleted at the next reset and can also be deleted by hand.'
    '{0}: {1:N1} MB Cache würden gelöscht.', '{0}: {1:N1} MB of cache would be deleted.'
    '{0} läuft noch (evtl. nur im Hintergrund). Jetzt beenden? Offene Tabs kommen beim nächsten Start meist wieder.', '{0} is still running (possibly only in the background). Close it now? Open tabs usually come back at the next start.'
    '{0}: übersprungen, weil er läuft.', '{0}: skipped because it is running.'
    '{0}: {1:N1} MB Cache gelöscht.', '{0}: {1:N1} MB of cache deleted.'
    'Kein Cache von Edge, Chrome, Brave oder Firefox gefunden.', 'No cache of Edge, Chrome, Brave or Firefox found.'
    'Zusammen: {0:N1} MB (Nur anzeigen, nichts gelöscht).', 'Total: {0:N1} MB (display only, nothing deleted).'
    'Zusammen: {0:N1} MB frei.', 'Total: {0:N1} MB freed.'
    'Gelöscht wird nur der Cache: Lesezeichen, Passwörter, Verlauf und Anmeldungen bleiben.', 'Only the cache is deleted: bookmarks, passwords, history and logins stay.'
    'Daten werden gesammelt (dauert etwa eine Minute) ...', 'Collecting data (takes about a minute) ...'
    '{0} nicht kopiert: {1}', '{0} not copied: {1}'
    'Statusbericht fehlt im Paket: {0}', 'Status report missing from the package: {0}'
    'Support-Paket gespeichert: {0}', 'Support package saved: {0}'
    'Enthält Computername, Benutzername, Programmliste und Netzwerkdaten. Nur an Personen weitergeben, denen du vertraust.', 'Contains computer name, user name, program list and network data. Only share it with people you trust.'
    'Support-Paket nicht erstellt: {0}', 'Support package not created: {0}'
    'Ordnergrößen auf {0} werden gemessen (kann einige Minuten dauern) ...', 'Measuring folder sizes on {0} (can take a few minutes) ...'
    'Größte Einträge auf {0}\', 'Largest entries on {0}\'
    'Größte Unterordner', 'Largest subfolders'
    'Nur Anzeige, hier wird nichts gelöscht. Ordner ohne Zugriffsrechte fehlen, die Werte können daher etwas zu klein sein.', 'Display only, nothing is deleted here. Folders without access rights are missing, so the values can be a little too small.'
    'C:\Windows\WinSxS wirkt größer, als es ist (viele Dateien sind nur verlinkt). Aufräumen dort nur über das Modul "Aufräumen".', 'C:\Windows\WinSxS looks bigger than it is (many files are only linked). Clean it only with the "Clean up" module.'
    'Keine Autostart-Einträge gefunden.', 'No startup entries found.'
    'Datei fehlt', 'file missing'
    'nicht signiert', 'not signed'
    'signiert', 'signed'
    'Signatur ungültig', 'signature invalid'
    'Herausgeber', 'Publisher'
    'Datei', 'File'
    'Autostart "{0}": {1}. Eintrag im Task-Manager (Reiter Autostart) prüfen bzw. deaktivieren.', 'Startup "{0}": {1}. Check or disable the entry in Task Manager (Startup apps tab).'
    '{0} Einträge ohne digitale Signatur. Das ist nicht automatisch schlimm, aber unbekannte Einträge lieber prüfen.', '{0} entries without a digital signature. That is not bad by itself, but check entries you do not know.'
    'Keine fehlenden Dateien oder ungültigen Signaturen.', 'No missing files or invalid signatures.'
    'Nur Anzeige, hier wird nichts geändert.', 'Display only, nothing is changed here.'
    'Kein Akku gefunden (z. B. Desktop-PC), nichts zu tun.', 'No battery found (e.g. desktop PC), nothing to do.'
    'Nennkapazität wird vom Gerät nicht gemeldet.', 'The device does not report the design capacity.'
    'Akku {0}: Nennkapazität {1:N0} mWh, voll geladen jetzt {2:N0} mWh = {3} %', 'Battery {0}: design capacity {1:N0} mWh, full charge now {2:N0} mWh = {3} %'
    'Der Akku hat deutlich nachgelassen (unter 60 %). Ein Austausch lohnt sich wahrscheinlich.', 'The battery has worn down a lot (below 60 %). A replacement is probably worth it.'
    'Der Akku hat etwas nachgelassen (unter 80 %). Nach einigen Jahren ist das normal.', 'The battery has worn down a little (below 80 %). That is normal after a few years.'
    'Die Akku-Kapazität ist gut.', 'The battery capacity is good.'
    'Kapazität nicht direkt lesbar: {0}', 'Capacity cannot be read directly: {0}'
    'Ladezyklen: {0}', 'Charge cycles: {0}'
    'Ausführlicher Akku-Bericht von Windows: {0}', 'Detailed battery report from Windows: {0}'
    'powercfg /batteryreport meldet Code {0}.', 'powercfg /batteryreport reports code {0}.'
    'Akku-Bericht nicht gespeichert: {0}', 'Battery report not saved: {0}'
    'Letztes Ergebnis ({0:dd.MM.yyyy HH:mm}): {1}', 'Last result ({0:yyyy-MM-dd HH:mm}): {1}'
    'Bisher kein Ergebnis eines Windows-Speichertests gefunden.', 'No result of a Windows memory test found so far.'
    'Der Test läuft beim Neustart vor Windows (etwa 10 bis 30 Minuten). Danach startet Windows normal und zeigt das Ergebnis nach der Anmeldung.', 'The test runs at restart before Windows (about 10 to 30 minutes). Then Windows starts normally and shows the result after you sign in.'
    'Windows-Speicherdiagnose jetzt öffnen?', 'Open Windows Memory Diagnostic now?'
    'Nicht gestartet.', 'Not started.'
    'Speicherdiagnose geöffnet. Im Fenster wählen: sofort neu starten und testen, oder beim nächsten Start testen.', 'Memory Diagnostic opened. In the window choose: restart now and test, or test at the next start.'
    'Speicherdiagnose nicht startbar: {0}', 'Memory Diagnostic could not be started: {0}'
    'Verlauf nicht gespeichert: {0}', 'History not saved: {0}'
    'Verlauf: erster gespeicherter Lauf. Ab dem nächsten Lauf gibt es hier einen Vergleich.', 'History: first saved run. From the next run on there is a comparison here.'
    'Vergleich mit dem letzten Lauf ({0}):', 'Compared with the last run ({0}):'
    '  {0} frei: {1} GB (vorher {2} GB, Änderung {3:+0.0;-0.0;0.0} GB)', '  {0} free: {1} GB (before {2} GB, change {3:+0.0;-0.0;0.0} GB)'
    '  {0} frei: {1} GB (neu)', '  {0} free: {1} GB (new)'
    '  Hinweise: {0} (vorher {1}, gleiche Module)', '  Notes: {0} (before {1}, same modules)'
    # Treiber (Übersicht und Updates)
    'Treiber', 'Driver'
    'Paket', 'Package'
    'Anbieter', 'Provider'
    'Datum', 'Date'
    'Gerät', 'Device'
    'Benutzte Treiber, die älter als 3 Jahre sind', 'Drivers in use that are older than 3 years'
    'Keine. Alle benutzten Drittanbieter-Treiber sind jünger als 3 Jahre.', 'None. All third-party drivers in use are less than 3 years old.'
    '{0} Geräte nutzen einen Treiber älter als 3 Jahre (das ist oft in Ordnung, z. B. bei Chipsatz-Treibern):', '{0} devices use a driver older than 3 years (often fine, e.g. for chipset drivers):'
    'Neuere Versionen: Modul "Treiber-Updates" prüft Windows Update; sonst auf der Seite des Geräte-Herstellers nachsehen.', 'Newer versions: the "Driver updates" module checks Windows Update; otherwise look on the device maker''s website.'
    'Installiert', 'Installed'
    'Neu', 'New'
    'Größe', 'Size'
    '"?" = nicht eindeutig zuzuordnen; Windows wählt beim Installieren selbst das passende Gerät.', '"?" = could not be matched exactly; Windows picks the right device itself when installing.'
    # Start, Hilfsfunktionen
    'Administratorrechte werden angefordert ...', 'Requesting administrator rights ...'
    'Installiere NuGet-Anbieter ...', 'Installing the NuGet provider ...'
    'Installiere Modul PSWindowsUpdate ...', 'Installing the PSWindowsUpdate module ...'
    '(j/N)', '(y/N)'
    '{0} nicht lesbar: {1}', '{0} could not be read: {1}'
    'noch nie', 'never'
    'heute', 'today'
    'gestern', 'yesterday'
    'vor {0:N0} Tagen', '{0:N0} days ago'
    'unbekannt', 'unknown'
    'Einstellungsdatei unlesbar, es gelten die Standardwerte (ausgenommene Laufwerke prüfen!): {0}', 'Settings file unreadable, defaults apply (check excluded drives!): {0}'
    'Kopie der alten Datei: {0}', 'Copy of the old file: {0}'
    'Archiv-Pflege: {0} alte Logs und {1} alte Treiber-Sicherungen gelöscht ({2:N1} MB frei).', 'Archive cleanup: deleted {0} old logs and {1} old driver backups ({2:N1} MB freed).'
    'Archiv-Pflege: nichts Altes zu löschen.', 'Archive cleanup: nothing old to delete.'
    'Archiv-Pflege: {0}', 'Archive cleanup: {0}'
    # Status / Warnungen / Bericht
    'Seit {0:N0} Tagen kein Neustart (Updates werden oft erst danach fertig).', 'No restart for {0:N0} days (updates often finish only after one).'
    'Laufwerk {0} fast voll: {1} GB frei ({2} %).', 'Drive {0} almost full: {1} GB free ({2} %).'
    'Datenträger {0}: Zustand {1}. Backup machen!', 'Disk {0}: health {1}. Make a backup!'
    'Datenträger {0} ist heiß: {1} °C.', 'Disk {0} is hot: {1} °C.'
    'Datenträger {0}: Verschleiß {1} %.', 'Disk {0}: wear {1} %.'
    'Die letzte Wartung ist über {0} Tage her.', 'The last maintenance was more than {0} days ago.'
    '{0}: {1}, letzter Neustart vor {2} Tagen', '{0}: {1}, last restart {2} days ago'
    'Keine Warnungen.', 'No warnings.'
    'Stand', 'As of'
    'letzter Neustart vor {0} Tagen', 'last restart {0} days ago'
    'Warnungen', 'Warnings'
    'Laufwerke', 'Drives'
    'Laufwerk', 'Drive'
    'Gesamt GB', 'Total GB'
    'Frei GB', 'Free GB'
    'Frei %', 'Free %'
    'Datenträger', 'Disks'
    'Name', 'Name'
    'Typ', 'Type'
    'Zustand', 'Health'
    'Temp. °C', 'Temp. °C'
    'Verschleiß %', 'Wear %'
    # Modulliste
    'Wiederherstellungspunkt', 'Restore point'
    'Punkt anlegen, bevor etwas geändert wird', 'Create one before anything is changed'
    'Treiber-Sicherung', 'Driver backup'
    'Alle Fremdtreiber nach Dokumente exportieren', 'Export all third-party drivers to Documents'
    'Treiber aufräumen', 'Clean up drivers'
    'Treiber-Updates', 'Driver updates'
    'Neue Treiber über Windows Update', 'New drivers via Windows Update'
    'Windows-Updates', 'Windows updates'
    'Software-Updates über Windows Update', 'Software updates via Windows Update'
    'Programme (winget)', 'Programs (winget)'
    'Microsoft 365 / Office', 'Microsoft 365 / Office'
    'Office-Update anstoßen', 'Trigger Office update'
    'Defender', 'Defender'
    'Signaturen + Schnellscan', 'Signatures + quick scan'
    'Aufräumen', 'Clean up'
    'Temp, Komponentenspeicher, Papierkorb', 'Temp, component store, recycle bin'
    'Archiv-Pflege', 'Archive cleanup'
    'Alte Logs und Treiber-Sicherungen löschen', 'Delete old logs and driver backups'
    'Speicher, Datenträger, Neustart, Wartungs-Alter', 'Storage, disks, restart, maintenance age'
    'Bericht exportieren', 'Export report'
    'Status als HTML + JSON speichern (z. B. USB-Stick)', 'Save status as HTML + JSON (e.g. USB stick)'
    'Systemdateien (DISM/SFC)', 'System files (DISM/SFC)'
    'Windows-Abbild und Systemdateien prüfen', 'Check Windows image and system files'
    'Health/SMART, Belegung, chkdsk, TRIM', 'Health/SMART, usage, chkdsk, TRIM'
    'Netzwerk', 'Network'
    'DNS leeren, Test, optional Reset', 'Flush DNS, test, optional reset'
    'Systembericht', 'System report'
    'Uptime, RAM, Autostart, Fehler, Abstürze', 'Uptime, RAM, autostart, errors, crashes'
    'Hardware-Inventar', 'Hardware inventory'
    'Board, BIOS, CPU, RAM-Riegel, GPU, TPM', 'Board, BIOS, CPU, RAM modules, GPU, TPM'
    'Windows entrümpeln', 'Debloat Windows'
    'Win11Debloat: Apps, Telemetrie, Werbung', 'Win11Debloat: apps, telemetry, ads'
    'Neustart-Optionen', 'Restart options'
    # Module
    'Übersprungen (Nur anzeigen).', 'Skipped (show only).'
    'Vor Wartung', 'Before maintenance'
    'Wiederherstellungspunkt angelegt.', 'Restore point created.'
    'Kein neuer Wiederherstellungspunkt angelegt: {0}', 'No new restore point created: {0}'
    'Konnte keinen Wiederherstellungspunkt anlegen: {0}', 'Could not create a restore point: {0}'
    'Windows legt standardmäßig nur einen Punkt je 24 Stunden an.', 'By default Windows creates only one restore point per 24 hours.'
    'Treiberbestand unverändert, die Sicherung vom {0} reicht. Keine neue angelegt (erzwingen: -BackupErzwingen).', 'Drivers unchanged, the backup from {0} is enough. No new one created (force: -BackupErzwingen).'
    'dd.MM.yyyy HH:mm', 'yyyy-MM-dd HH:mm'
    'Exportiere nach {0} ...', 'Exporting to {0} ...'
    'Treiber-Export ist leer.', 'Driver export is empty.'
    'ZIP ist leer.', 'ZIP is empty.'
    'Treiber gesichert: {0:N1} MB als ZIP {1:N1} MB. Wiederherstellen: ZIP entpacken, dann pnputil /add-driver *.inf /subdirs /install', 'Drivers backed up: {0:N1} MB, as ZIP {1:N1} MB. To restore: extract the ZIP, then pnputil /add-driver *.inf /subdirs /install'
    'Treiber gesichert ({0:N1} MB, ZIP nicht möglich: {1}). Wiederherstellen: pnputil /add-driver *.inf /subdirs /install', 'Drivers backed up ({0:N1} MB, ZIP not possible: {1}). To restore: pnputil /add-driver *.inf /subdirs /install'
    'Aufbewahrung: Logs {0} Tage (die 3 neuesten bleiben), Treiber-Sicherungen max. {1} Stück bzw. {2} Tage (die neueste bleibt immer).', 'Retention: logs {0} days (the 3 newest are kept), driver backups max. {1} copies or {2} days (the newest is always kept).'
    'Ändern im Menü unter [E] Einstellungen.', 'Change it in the menu under [E] Settings.'
    'Win11Debloat (wird nicht automatisch gelöscht)', 'Win11Debloat (not deleted automatically)'
    'Ordner', 'Folder'
    'Dateien', 'Files'
    'Größe MB', 'Size MB'
    'Nur anzeigen: nichts gelöscht.', 'Show only: nothing deleted.'
    'Bericht gespeichert: {0}.html (und .json)', 'Report saved: {0}.html (and .json)'
    'Bericht nicht gespeichert: {0}', 'Report not saved: {0}'
    'Treiberbestand analysieren', 'Analyzing drivers'
    'Alte Treiberpakete entfernen', 'Removing old driver packages'
    'Nichts zu entfernen.', 'Nothing to remove.'
    '{0} bleibt erhalten (noch in Benutzung oder nicht löschbar, Code {1}).', '{0} is kept (still in use or cannot be deleted, code {1}).'
    '{0} Geister-Einträge entfernt. Windows legt sie beim Anstecken neu an.', '{0} ghost entries removed. Windows recreates them when the device is plugged in.'
    'Keine {0} verfügbar.', 'No {0} available.'
    '{0} {1} verfügbar:', '{0} {1} available:'
    'winget wurde nicht gefunden. Im Microsoft Store "App-Installer" installieren/aktualisieren.', 'winget was not found. Install/update "App Installer" from the Microsoft Store.'
    'Store-Apps ...', 'Store apps ...'
    'Keine Click-to-Run-Office-Installation gefunden.', 'No Click-to-Run Office installation found.'
    'Office-Update angestoßen (läuft ggf. im Hintergrund weiter).', 'Office update triggered (may continue in the background).'
    'Signaturen: {0} vom {1:dd.MM.yyyy}', 'Signatures: {0} from {1:yyyy-MM-dd}'
    'Echtzeitschutz ist aktiv.', 'Real-time protection is on.'
    'Echtzeitschutz ist AUS.', 'Real-time protection is OFF.'
    '{0} Bedrohungs-Erkennung(en) in den letzten 30 Tagen (Windows-Sicherheit prüfen).', '{0} threat detection(s) in the last 30 days (check Windows Security).'
    'Keine Erkennungen in den letzten 30 Tagen.', 'No detections in the last 30 days.'
    'Signaturen aktualisiert.', 'Signatures updated.'
    'Schnellscan läuft ...', 'Quick scan running ...'
    'Schnellscan abgeschlossen.', 'Quick scan finished.'
    'Defender nicht verfügbar (evtl. anderer Virenscanner aktiv): {0}', 'Defender not available (another antivirus may be active): {0}'
    '{0} liegt auf einem ausgenommenen Laufwerk, übersprungen.', '{0} is on an excluded drive, skipped.'
    '{0} Temp-Dateien (älter als 3 Tage) = {1} MB würden gelöscht.', '{0} temp files (older than 3 days) = {1} MB would be deleted.'
    'Temp-Dateien (älter als 3 Tage) bereinigt: {0} Dateien, ca. {1} MB. Dateien in Benutzung bleiben.', 'Temp files (older than 3 days) cleaned: {0} files, about {1} MB. Files in use are kept.'
    'Komponentenspeicher aufräumen (DISM)', 'Cleaning up the component store (DISM)'
    'Systemlaufwerk {0}: ist ausgenommen, übersprungen.', 'System drive {0}: is excluded, skipped.'
    'Papierkorb leeren auf {0}? (Inhalt ist danach weg)', 'Empty the recycle bin on {0}? (contents will be gone)'
    'Papierkorb auf {0}: geleert.', 'Recycle bin on {0}: emptied.'
    'Papierkorb auf {0}: nicht geleert (evtl. schon leer).', 'Recycle bin on {0}: not emptied (maybe already empty).'
    'Freier Platz auf {0}: insgesamt {1} MB mehr.', 'Free space on {0}: {1} MB more in total.'
    'Vollständige Reparatur (DISM RestoreHealth + SFC) übersprungen (Nur anzeigen).', 'Full repair (DISM RestoreHealth + SFC) skipped (show only).'
    'DISM: Windows-Abbild reparieren', 'DISM: repairing the Windows image'
    'DISM abgeschlossen.', 'DISM finished.'
    'DISM meldet Code {0}.', 'DISM reports code {0}.'
    'SFC: Systemdateien prüfen', 'SFC: checking system files'
    'Details bei Bedarf: %windir%\Logs\CBS\CBS.log', 'Details if needed: %windir%\Logs\CBS\CBS.log'
    'Datenträger-Gesundheit', 'Disk health'
    '{0}: {1} °C, Verschleiß {2}, Betriebsstunden {3}, Lesefehler {4}', '{0}: {1} °C, wear {2}, power-on hours {3}, read errors {4}'
    '{0}: Zustand = {1}. Backup machen!', '{0}: health = {1}. Make a backup!'
    'Belegung', 'Usage'
    'ausgenommen', 'excluded'
    'ja', 'yes'
    'Laufwerk {0}: hat weniger als 10 % frei.', 'Drive {0}: has less than 10 % free.'
    'chkdsk meldet für {0}: Code {1}. Dateisystem reparieren lassen: chkdsk {0}: /f (ggf. beim nächsten Neustart).', 'chkdsk reports for {0}: code {1}. Have the file system repaired: chkdsk {0}: /f (possibly at the next restart).'
    'Von chkdsk, TRIM und Defrag ausgenommen: {0}', 'Excluded from chkdsk, TRIM and defrag: {0}'
    'Dateisystem prüfen (chkdsk /scan, nur lesen)', 'Checking file systems (chkdsk /scan, read-only)'
    'Optimieren (SSD: TRIM, HDD: Defrag)', 'Optimizing (SSD: TRIM, HDD: defrag)'
    'Internet erreichbar (1.1.1.1).', 'Internet reachable (1.1.1.1).'
    'Keine Verbindung zu 1.1.1.1.', 'No connection to 1.1.1.1.'
    'DNS-Auflösung funktioniert.', 'DNS resolution works.'
    'DNS-Auflösung fehlgeschlagen.', 'DNS resolution failed.'
    'DNS-Cache geleert.', 'DNS cache flushed.'
    'Winsock und TCP/IP komplett zurücksetzen? (Neustart nötig)', 'Fully reset Winsock and TCP/IP? (restart required)'
    'Netzwerk-Stack zurückgesetzt, Neustart erforderlich.', 'Network stack reset, restart required.'
    'Windows:       {0} (Build {1})', 'Windows:       {0} (build {1})'
    'Letzter Start: {0:dd.MM.yyyy HH:mm} ({1:N1} Tage her)', 'Last boot:     {0:yyyy-MM-dd HH:mm} ({1:N1} days ago)'
    'Herunterfahren mit Schnellstart ist kein echter Neustart. Für einen frischen Zustand "Neu starten" wählen.', 'Shutting down with Fast Startup is not a real restart. Choose "Restart" for a fresh state.'
    'RAM:           {0:N1} GB frei von {1:N1} GB', 'RAM:           {0:N1} GB free of {1:N1} GB'
    'Autostart-Einträge', 'Autostart entries'
    '{0} Einträge:', '{0} entries:'
    'Abstürze und unerwartete Neustarts (30 Tage)', 'Crashes and unexpected restarts (30 days)'
    '{0}x unerwartetes Herunterfahren/Absturz (Kernel-Power 41), zuletzt {1:dd.MM.yyyy HH:mm}.', '{0}x unexpected shutdown/crash (Kernel-Power 41), last on {1:yyyy-MM-dd HH:mm}.'
    'Keine unerwarteten Neustarts (Kernel-Power 41).', 'No unexpected restarts (Kernel-Power 41).'
    '{0} Minidump(s) der letzten 30 Tage in {1} (Bluescreens).', '{0} minidump(s) from the last 30 days in {1} (blue screens).'
    'Keine Minidumps der letzten 30 Tage.', 'No minidumps from the last 30 days.'
    'Fehlerereignisse (kritisch/Fehler) der letzten 7 Tage', 'Error events (critical/error) of the last 7 days'
    'Keine Fehlerereignisse.', 'No error events.'
    '{0} Ereignisse, häufigste Quellen:', '{0} events, most frequent sources:'
    'WHEA-Ereignisse = Hardwarefehler (CPU/RAM/PCIe). Bei gebrauchter Hardware ernst nehmen.', 'WHEA events = hardware errors (CPU/RAM/PCIe). Take them seriously on used hardware.'
    'Mainboard und BIOS', 'Mainboard and BIOS'
    'Mainboard/BIOS', 'Mainboard/BIOS'
    'Mainboard: {0} {1}', 'Mainboard: {0} {1}'
    'BIOS:      {0}, Version {1}, Datum {2:dd.MM.yyyy}', 'BIOS:      {0}, version {1}, date {2:yyyy-MM-dd}'
    'Prozessor', 'Processor'
    'Kerne', 'Cores'
    'Sockel', 'Socket'
    'Arbeitsspeicher (Riegel laut SMBIOS)', 'Memory (modules according to SMBIOS)'
    'Keine Riegel-Daten verfügbar.', 'No memory module data available.'
    'Hersteller', 'Manufacturer'
    'Teilenummer', 'Part number'
    'Nenn MHz', 'Rated MHz'
    'Aktuell MHz', 'Current MHz'
    'Gesamt: {0} GB in {1} Riegel(n)', 'Total: {0} GB in {1} module(s)'
    'Hinweis: Mindestens ein Riegel läuft langsamer als sein Nenntakt (XMP/EXPO aus oder Board begrenzt).', 'Note: at least one module runs slower than its rated speed (XMP/EXPO off or limited by the board).'
    'Grafik', 'Graphics'
    'Grafikkarte', 'Graphics card'
    'Treiberdatum', 'Driver date'
    'dd.MM.yyyy', 'yyyy-MM-dd'
    'Sicherheit (Windows 11-Voraussetzungen)', 'Security (Windows 11 requirements)'
    'Secure Boot: {0}', 'Secure Boot: {0}'
    'an', 'on'
    'aus', 'off'
    'Secure Boot: nicht abfragbar (Legacy-BIOS/CSM oder nicht unterstützt).', 'Secure Boot: not queryable (legacy BIOS/CSM or not supported).'
    'TPM: vorhanden = {0}, bereit = {1}', 'TPM: present = {0}, ready = {1}'
    'TPM: nicht abfragbar.', 'TPM: not queryable.'
    # Startoptionen
    'BitLocker ist aktiv: Windows kann nach dem Recovery-Key fragen. Key bereithalten!', 'BitLocker is on: Windows may ask for the recovery key. Have it ready!'
    'Jetzt neu starten?', 'Restart now?'
    'Kein Neustart. Das gesetzte Flag bleibt aktiv, bis du es zurücksetzt (Neustart-Optionen, Punkt [8]).', 'No restart. The flag stays active until you reset it (restart options, item [8]).'
    'Kein Neustart.', 'No restart.'
    'Neustart in 10 Sekunden (abbrechen: shutdown /a).', 'Restarting in 10 seconds (cancel: shutdown /a).'
    'Wartung: {0}', 'Maintenance: {0}'
    'shutdown meldet Code {0} (Option auf diesem System nicht verfügbar?).', 'shutdown reports code {0} (option not available on this system?).'
    'Fehler beim Setzen des Flags.', 'Error setting the flag.'
    'Nächster Start: {0}.', 'Next boot: {0}.'
    'Das Flag bleibt, bis du es zurücksetzt (Neustart-Optionen, Punkt [8])!', 'The flag stays until you reset it (restart options, item [8])!'
    'Startflags konnten nicht entfernt werden: {0}. Kein Neustart.', 'Boot flags could not be removed: {0}. No restart.'
    'Kein dauerhaftes Flag (einmaliger Safe-Mode-Start). Ein normaler Neustart genügt.', 'No permanent flag (one-time safe mode boot). A normal restart is enough.'
    'Normaler Neustart', 'Normal restart'
    'Nichts zu tun: kein Startflag gesetzt.', 'Nothing to do: no boot flag set.'
    'Startflags entfernt: {0}. Nächster Start = Normal.', 'Boot flags removed: {0}. Next boot = normal.'
    'Startprotokoll aus.', 'Boot log off.'
    'Startprotokoll an (ab dem nächsten Start, Datei: %windir%\ntbtlog.txt).', 'Boot log on (from the next boot, file: %windir%\ntbtlog.txt).'
    'Altes F8-Bootmenü aus (Standard).', 'Legacy F8 boot menu off (standard).'
    'Altes F8-Bootmenü an. Auf schnellen UEFI/SSD-Systemen ist F8 oft schwer zu treffen; "Erweiterte Startoptionen" (Punkt [5]) ist zuverlässiger.', 'Legacy F8 boot menu on. On fast UEFI/SSD systems F8 is often hard to hit; "Advanced startup" (item [5]) is more reliable.'
    'Abgesicherter Modus (nur Windows-Standardtreiber)', 'Safe mode (Windows default drivers only)'
    'Abgesicherter Modus mit Netzwerk', 'Safe mode with networking'
    'Abgesicherter Modus mit Eingabeaufforderung', 'Safe mode with command prompt'
    'Neustart ins UEFI/BIOS-Setup', 'Restart into UEFI/BIOS setup'
    'Dort: Problembehandlung > Erweiterte Optionen > Starteinstellungen (Safe-Mode-Varianten, Startprotokoll, niedrige Auflösung, Treibersignatur-Prüfung aus) oder UEFI-Firmwareeinstellungen.', 'There: Troubleshoot > Advanced options > Startup Settings (safe mode variants, boot log, low resolution, disable driver signature enforcement) or UEFI Firmware Settings.'
    'Neustart in die erweiterten Startoptionen', 'Restart into advanced startup'
    'Aktuell läuft:   {0}', 'Running now:    {0}'
    'ABGESICHERT ({0})', 'SAFE MODE ({0})'
    'Normal', 'Normal'
    'Safe-Mode-Flag: {0}', 'Safe mode flag: {0}'
    'nicht gesetzt', 'not set'
    '{0} + Eingabeaufforderung', '{0} + command prompt'
    'Startprotokoll: {0}', 'Boot log:       {0}'
    'F8-Bootmenü:    {0}', 'F8 boot menu:   {0}'
    '  [1] Abgesicherter Modus minimal        nur Windows-Standardtreiber, kein Netzwerk', '  [1] Safe mode minimal                  Windows default drivers only, no network'
    '  [2] Abgesicherter Modus mit Netzwerk   Standardtreiber + Netzwerktreiber', '  [2] Safe mode with networking         default drivers + network drivers'
    '  [3] Abgesicherter Modus mit Eingabeaufforderung', '  [3] Safe mode with command prompt'
    '  [4] UEFI/BIOS-Setup                    Neustart direkt in die Firmware (nur UEFI-Systeme)', '  [4] UEFI/BIOS setup                    restart directly into the firmware (UEFI systems only)'
    '  [5] Erweiterte Startoptionen           Windows-RE: Starteinstellungen, Eingabeaufforderung, Wiederherstellung', '  [5] Advanced startup                   Windows RE: startup settings, command prompt, recovery'
    '  [6] Startprotokoll ein/aus             schreibt die geladenen Treiber nach %windir%\ntbtlog.txt', '  [6] Boot log on/off                    writes the loaded drivers to %windir%\ntbtlog.txt'
    '  [7] Altes F8-Bootmenü ein/aus', '  [7] Legacy F8 boot menu on/off'
    '  [8] Normal starten                     Startflags (Safe Mode, Startprotokoll) entfernen + Neustart', '  [8] Boot normally                      remove boot flags (safe mode, boot log) + restart'
    '  [9] Einmalig anderes System starten    z. B. SteamOS oder Linux auf einer zweiten SSD', '  [9] Boot another system once          e.g. SteamOS or Linux on a second SSD'
    'Kein anderes System im UEFI gefunden (nur UEFI-Systeme; die zweite SSD muss eingebaut sein).', 'No other system found in UEFI (UEFI systems only; the second SSD must be installed).'
    'Alternative: beim Einschalten das Bootmenü der Hauptplatine öffnen (oft F8, F11 oder F12).', 'Alternative: open the motherboard boot menu at power-on (often F8, F11 or F12).'
    'bcdedit meldet Code {0}. Bootmenü der Hauptplatine benutzen (oft F8, F11 oder F12).', 'bcdedit reports code {0}. Use the motherboard boot menu (often F8, F11 or F12).'
    'Nur der nächste Start geht nach "{0}". Danach startet wieder Windows.', 'Only the next boot goes to "{0}". After that Windows starts again.'
    'Tipp bei Dual-Boot mit Linux/SteamOS: Geht die Uhr in Windows danach falsch, hilft (als Administrator): reg add HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f', 'Tip for dual boot with Linux/SteamOS: if the Windows clock is wrong afterwards, run (as administrator): reg add HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f'
    'Neustart in "{0}"', 'Restart into "{0}"'
    'Safe Mode, UEFI/BIOS, anderes System', 'Safe mode, UEFI/BIOS, other system'
    '  [0] Zurück', '  [0] Back'
    'Auswahl', 'Choice'
    # Debloat
    'Win11Debloat.ps1 fehlt im Paket.', 'Win11Debloat.ps1 is missing from the package.'
    'Nur interaktiv verfügbar.', 'Only available interactively.'
    'Win11Debloat ist für Windows 11 gedacht, dieses System ist älter.', 'Win11Debloat is meant for Windows 11; this system is older.'
    'Trotzdem fortfahren?', 'Continue anyway?'
    'Win11Debloat entfernt vorinstallierte Apps und schaltet Telemetrie, Werbung und KI-Funktionen ab.', 'Win11Debloat removes preinstalled apps and turns off telemetry, ads and AI features.'
    'Die Änderungen lassen sich meist rückgängig machen; ein Wiederherstellungspunkt wird mit angelegt.', 'Most changes can be undone; a restore point is created as well.'
    '  [1] Oberfläche öffnen        Einstellungen und Apps im Fenster auswählen (empfohlen)', '  [1] Open the window          choose settings and apps in a window (recommended)'
    '  [2] Konsolenmenü             gleiche Auswahl ohne Fenster', '  [2] Console menu             same choices without a window'
    '  [3] Standardprofil           Standard-Tweaks + Standard-Apps entfernen, ohne weitere Rückfrage', '  [3] Default profile          default tweaks + remove default apps, without further questions'
    '  [4] Standardprofil (leicht)  wie [3], aber ohne App-Entfernung', '  [4] Default profile (lite)   like [3], but without removing apps'
    'Abgebrochen.', 'Cancelled.'
    'Standardprofil jetzt ohne weitere Rückfrage anwenden?', 'Apply the default profile now without further questions?'
    'Paket geprüft und entpackt.', 'Package verified and extracted.'
    'Win11Debloat wurde mit Code {0} beendet.', 'Win11Debloat exited with code {0}.'
    'Win11Debloat beendet.', 'Win11Debloat finished.'
    'Sicherungen, Protokolle und letzte Einstellungen von Win11Debloat: {0}', 'Backups, logs and last settings of Win11Debloat: {0}'
    # Ablauf, Menü, Einstellungen, Info
    'Unbekanntes Modul: {0}', 'Unknown module: {0}'
    '  {0}  |  {1} (Build {2})  |  Uptime {3:N1} Tage  |  {4}: {5:N0} GB frei', '  {0}  |  {1} (build {2})  |  uptime {3:N1} days  |  {4}: {5:N0} GB free'
    '  Letzter Lauf: {0}', '  Last run: {0}'
    '  Ausgenommene Laufwerke: {0}', '  Excluded drives: {0}'
    '  Sprache: Deutsch (ändern unter [E])', '  Language: English (change under [E])'
    'Einstellungen', 'Settings'
    '1) Laufwerke von der Wartung ausnehmen', '1) Exclude drives from maintenance'
    'Wartung?', 'Maintained?'
    'Ausgenommene Laufwerke bekommen kein chkdsk, kein TRIM/Defrag, keine Temp-Bereinigung und keinen geleerten Papierkorb.', 'Excluded drives get no chkdsk, no TRIM/defrag, no temp cleanup and no emptied recycle bin.'
    'Dauerhaft gespeichert: {0}', 'Saved permanently: {0}'
    'keine', 'none'
    'Neue Liste (z. B. E oder E,F; - = keine; Enter = unverändert)', 'New list (e.g. E or E,F; - = none; Enter = unchanged)'
    'Keine gültigen Laufwerksbuchstaben erkannt, nichts geändert.', 'No valid drive letters recognized, nothing changed.'
    'Gespeichert. Ausgenommen: {0}', 'Saved. Excluded: {0}'
    'Einstellungen konnten nicht gespeichert werden.', 'Settings could not be saved.'
    '2) Aufbewahrung: was bei jedem Start automatisch gelöscht wird', '2) Retention: what is deleted automatically on every start'
    'Aktuell: Logs {0} Tage (die 3 neuesten bleiben), Treiber-Sicherungen max. {1} Stück / {2} Tage (die neueste bleibt immer).', 'Currently: logs {0} days (the 3 newest are kept), driver backups max. {1} copies / {2} days (the newest is always kept).'
    'Logs behalten (Tage)', 'Keep logs (days)'
    'Treiber-Sicherungen behalten (Anzahl)', 'Keep driver backups (count)'
    'Treiber-Sicherungen behalten (Tage)', 'Keep driver backups (days)'
    '{0} [{1}] (Enter = unverändert)', '{0} [{1}] (Enter = unchanged)'
    'Ungültige Eingabe (ganze Zahl ab 1), nichts geändert.', 'Invalid input (whole number from 1), nothing changed.'
    '3) Berichtsordner für den Export (z. B. E:\Wartung-Berichte auf dem USB-Stick)', '3) Report folder for the export (e.g. E:\Wartung-Berichte on the USB stick)'
    'Standard', 'Default'
    'Ordner [{0}] (- = Standard, Enter = unverändert)', 'Folder [{0}] (- = default, Enter = unchanged)'
    '4) Sprache', '4) Language'
    'Aktuell: {0}', 'Currently: {0}'
    'automatisch (Windows-Sprache)', 'automatic (Windows language)'
    'Deutsch', 'German'
    'Englisch', 'English'
    'A = automatisch, D = Deutsch, EN = Englisch (Enter = unverändert)', 'A = automatic, DE = German, EN = English (Enter = unchanged)'
    'Einstellungen gespeichert.', 'Settings saved.'
    'Modus "Nur anzeigen": es wird nichts verändert.', 'Mode "show only": nothing is changed.'
    'Windows läuft im abgesicherten Modus ({0}). Updates/winget gehen hier meist nicht.', 'Windows is running in safe mode ({0}). Updates/winget usually do not work here.'
    '[S] Standardlauf (* markiert)   [K] Komplett (alle außer Debloat und Neustart-Optionen)   [E] Einstellungen   [H] Hilfe   [0] Beenden', '[S] Standard run (* marked)   [K] Complete (all except debloat and restart options)   [E] Settings   [H] Help   [0] Exit'
    'Auswahl (z. B. 3,6,11 oder S)', 'Choice (e.g. 3,6,11 or S)'
    'Keine gültige Auswahl.', 'No valid choice.'
    '[{0}/{1}] {2}', '[{0}/{1}] {2}'
    '{0} fehlgeschlagen: {1}', '{0} failed: {1}'
    'Zusammenfassung', 'Summary'
    'Modul', 'Module'
    'Status', 'Status'
    'Hinweise', 'Notes'
    'Dauer', 'Duration'
    'OK', 'OK'
    'Fehler', 'Error'
    'Geister-Einträge entfernt:         {0}', 'Ghost entries removed:            {0}'
    'Mindestens ein Modul ist fehlgeschlagen (Details im Protokoll).', 'At least one module failed (details in the log).'
    'Protokoll: {0}', 'Log: {0}'
    'Ein Neustart ist nötig, um die Änderungen abzuschließen.', 'A restart is needed to finish the changes.'
    'Kein Neustart erforderlich.', 'No restart required.'
    'Geplante Aufgabe und Verknüpfung einrichten', 'Setting up the scheduled task and shortcut'
    "Aufgabe '{0}' angelegt: startet per Klick UND automatisch alle 4 Wochen (sonntags 12:00).", "Task '{0}' created: starts on click AND automatically every 4 weeks (Sundays 12:00)."
    "Aufgabe '{0}' angelegt: startet nur, wenn du die Verknüpfung anklickst.", "Task '{0}' created: starts only when you click the shortcut."
    'PC Maintenance starten', 'Start PC Maintenance'
    'Desktop-Verknüpfung "{0}" erstellt (startet ohne UAC-Abfrage).', 'Desktop shortcut "{0}" created (starts without a UAC prompt).'
    'Einrichtung fehlgeschlagen: {0}', 'Setup failed: {0}'
    'Fertig. Zum Schließen Enter drücken', 'Done. Press Enter to close'
    'Fernabfrage (nur lesend)', 'Remote query (read-only)'
    'Bericht: {0}.html', 'Report: {0}.html'
    '{0} nicht erreichbar oder Remoting aus: {1}', '{0} not reachable or remoting off: {1}'
    'Neustart-Optionen sind nur interaktiv verfügbar.', 'Restart options are only available interactively.'
    'Enter für zurück zum Menü', 'Press Enter to return to the menu'
    'Enter = weiter', 'Enter = continue'
    # Treiber (Inventur, Bewertung, Problemgeräte)
    'startet nicht (Code 10)', 'cannot start (code 10)'
    'deaktiviert (Code 22)', 'disabled (code 22)'
    'kein Treiber (Code 28)', 'no driver (code 28)'
    'funktioniert nicht (Code 31)', 'not working (code 31)'
    'Treiber beschädigt oder fehlt (Code 39)', 'driver damaged or missing (code 39)'
    'hat einen Fehler gemeldet (Code 43)', 'reported a problem (code 43)'
    'Signatur nicht prüfbar (Code 52)', 'signature cannot be verified (code 52)'
    'Code {0}', 'code {0}'
    'Treiber-Inventur', 'Driver inventory'
    'Gerät {0} von {1}', 'Device {0} of {1}'
    'von angeschlossenem Gerät benutzt', 'used by a connected device'
    'Erweiterung (Extension), nur melden', 'extension, report only'
    'Microsoft-Paket', 'Microsoft package'
    'Drucker/Scanner', 'printer/scanner'
    'Ausnahmeliste', 'exception list'
    'neueste Version der Familie', 'newest version of the family'
    'nur nicht angeschlossene Geräte (Rückfrage)', 'only devices not connected (asks first)'
    'ohne Gerät (wird entfernt)', 'no device (will be removed)'
    'Original', 'Original'
    'Klasse', 'Class'
    'Geräte da/weg', 'Devices here/gone'
    'Bewertung', 'Rating'
    'Keine gültige Treiber-Sicherung gefunden, es wird nichts gelöscht.', 'No valid driver backup found, nothing will be deleted.'
    'Sicherung: {0}', 'Backup: {0}'
    '{0} entfernt ({1}, {2}, {3}).', '{0} removed ({1}, {2}, {3}).'
    '"{0}" wurde früher entfernt und ist wieder da. Meist installiert eine Hersteller-App es neu (z. B. Armoury Crate oder die Audio-Software der Hauptplatine). Dauerhaft: Einstellungen > Apps > Installierte Apps, diese App deinstallieren, statt das Gerät immer wieder zu löschen.', '"{0}" was removed before and is back. Usually a manufacturer app installs it again (e.g. Armoury Crate or the motherboard audio software). For good: Settings > Apps > Installed apps, uninstall that app instead of deleting the device again and again.'
    'Liste vorher gesichert: {0}', 'List saved first: {0}'
    '{0} Treiberpakete von Drittanbietern: {1} von angeschlossenen Geräten benutzt, {2} nur von nicht angeschlossenen, {3} ohne jedes Gerät.', '{0} third-party driver packages: {1} used by connected devices, {2} only by devices not connected, {3} without any device.'
    '{0} Erweiterungs-Pakete (Klasse Extension): Windows ordnet sie keinem Gerät zu, sie sind aber oft an vorhandenen Geräten aktiv. Sie werden nur gemeldet, nie gelöscht: {1}', '{0} extension packages (class Extension): Windows maps them to no device, but they are often active on existing devices. They are only reported, never deleted: {1}'
    'Keine Pakete ohne Gerät oder nur für nicht angeschlossene Geräte, die entfernt werden dürfen.', 'No packages without a device or only for devices not connected that may be removed.'
    'Entfernbar: {0} ohne jedes Gerät, {1} nur nach Rückfrage (Geräte zurzeit nicht angeschlossen):', 'Removable: {0} without any device, {1} only after asking (devices currently not connected):'
    '{0} Pakete stehen auf der Ausnahmeliste (Einstellungen [E], Punkt 6).', '{0} packages are on the exception list (settings [E], item 6).'
    'Das Datum dient nur zur Info, gelöscht wird nie nach Alter.', 'The date is for information only; nothing is deleted because of its age.'
    'Geräte mit Problemen', 'Devices with problems'
    '{0} angeschlossene Geräte melden ein Problem:', '{0} connected devices report a problem:'
    'Entfernen samt Treiberpaket: Modul "Problemgeräte" (nur im Menü).', 'To remove them with their driver package: module "Problem devices" (menu only).'
    'Keine Geräte mit Problemen.', 'No devices with problems.'
    'Nur anzeigen: {0} würden entfernt, {1} nur nach Rückfrage.', 'Display only: {0} would be removed, {1} only after asking.'
    '{0} Pakete ohne jedes Gerät entfernen (vorher wird gesichert)?', 'Remove {0} packages without any device (a backup is made first)?'
    '{0} Pakete für nicht angeschlossene Geräte bleiben (nur mit Rückfrage im Menü).', '{0} packages for devices not connected stay (only after asking in the menu).'
    'Pakete, deren Geräte zurzeit nicht angeschlossen sind (z. B. Handy, Drucker, USB-Stick):', 'Packages whose devices are currently not connected (e.g. phone, printer, USB stick):'
    'Welche entfernen? Nummern (z. B. 1,3-5), A = alle, Enter = keine', 'Which to remove? Numbers (e.g. 1,3-5), A = all, Enter = none'
    'Nichts ausgewählt, nichts entfernt.', 'Nothing selected, nothing removed.'
    'Treiberpakete vorher {0}, nachher {1} ({2} entfernt).', 'Driver packages before {0}, after {1} ({2} removed).'
    'Nach dem Neustart Ton, Maus, Tastatur und andere Geräte kurz testen. Rückgängig: Sicherung entpacken, dann pnputil /add-driver "<Ordner>\*.inf" /subdirs /install', 'After the restart briefly test sound, mouse, keyboard and other devices. To undo: unpack the backup, then pnputil /add-driver "<folder>\*.inf" /subdirs /install'
    'Nicht angeschlossene Geräte-Einträge (Geister)', 'Entries of devices not connected (ghosts)'
    'Keine entfernbaren Geister-Einträge.', 'No removable ghost entries.'
    '{0} Einträge nicht angeschlossener Geräte (USB, HID, Monitor, Audio-Endpunkte u. a.; Windows-eigene Einträge, Drucker und Ausnahmen bleiben außen vor).', '{0} entries of devices not connected (USB, HID, monitor, audio endpoints and more; Windows entries, printers and exceptions are left out).'
    'Diese Einträge entfernen (Liste wird vorher als CSV gesichert)?', 'Remove these entries (the list is saved as CSV first)?'
    'Nicht entfernt. Entfernen: hier mit j bestätigen oder Parameter -GeisterEntfernen.', 'Not removed. To remove: confirm with y here or use the parameter -GeisterEntfernen.'
    '1. Geister: nicht angeschlossene Geräte', '1. Ghosts: devices not connected'
    '2. Angeschlossene Geräte mit Fehler oder deaktiviert', '2. Connected devices with an error or disabled'
    '3. Pakete ohne Gerät (0/0)', '3. Packages without a device (0/0)'
    '4. Pakete nur mit nicht angeschlossenen Geräten', '4. Packages only with devices not connected'
    '5. Pakete in Benutzung', '5. Packages in use'
    'Treiber-Inventur {0}, {1}', 'Driver inventory {0}, {1}'
    'Geräte: {0}, davon nicht angeschlossen: {1}. Treiberpakete von Drittanbietern: {2}.', 'Devices: {0}, not connected: {1}. Third-party driver packages: {2}.'
    'Bewertung: {0} ohne Gerät (würden entfernt), {1} nur nach Rückfrage, {2} bleiben.', 'Rating: {0} without a device (would be removed), {1} only after asking, {2} stay.'
    'Bericht: {0}.txt (Pakete zusätzlich als CSV für Excel)', 'Report: {0}.txt (packages also as CSV for Excel)'
    'Keine angeschlossenen Geräte mit Problemen.', 'No connected devices with problems.'
    'Bei "kein Treiber (Code 28)" hilft Entfernen nicht, dann besser Modul "Treiber-Updates" oder die Seite des Herstellers.', 'For "no driver (code 28)" removing does not help; use the module "Driver updates" or the manufacturer''s website instead.'
    'Welche Geräte samt Treiberpaket entfernen? Nummern (z. B. 1,3), Enter = keine', 'Which devices to remove with their driver package? Numbers (e.g. 1,3), Enter = none'
    'Nichts ausgewählt.', 'Nothing selected.'
    '{0} Gerät(e) entfernen? Vorher wird gesichert.', 'Remove {0} device(s)? A backup is made first.'
    'Abgebrochen, nichts geändert.', 'Cancelled, nothing changed.'
    'Gerät entfernt: {0}', 'Device removed: {0}'
    'Gerät nicht entfernt (Code {0}): {1}', 'Device not removed (code {0}): {1}'
    'Paket {0} bleibt: noch von {1} benutzt.', 'Package {0} stays: still used by {1}.'
    'Paket {0} bleibt (geschützt).', 'Package {0} stays (protected).'
    'Taucht ein entferntes Gerät nach dem Neustart wieder auf, installiert es meist eine Hersteller-App neu. Dann die App unter Einstellungen > Apps > Installierte Apps deinstallieren.', 'If a removed device comes back after the restart, usually a manufacturer app installs it again. Then uninstall that app under Settings > Apps > Installed apps.'
    'Die alten Versionen räumt das Modul "Treiber aufräumen" beim nächsten Lauf weg (nach Sicherung).', 'The module "Clean up drivers" removes the old versions on its next run (after a backup).'
    '6) Treiber: Sicherungsziel und Ausnahmen', '6) Drivers: backup folder and exceptions'
    'Pakete auf der Ausnahmeliste werden nie gelöscht. Ausgenommene Laufwerke dürfen trotzdem Sicherungsziel sein.', 'Packages on the exception list are never deleted. Excluded drives may still be the backup target.'
    'Ordner für Treiber-Sicherungen [{0}] (- = Standard, Enter = unverändert)', 'Folder for driver backups [{0}] (- = default, Enter = unchanged)'
    '{0} [{1}] (Komma-Liste, - = leer, Enter = unverändert)', '{0} [{1}] (comma list, - = empty, Enter = unchanged)'
    'Anbieter (Teil des Namens, z. B. Samsung)', 'Providers (part of the name, e.g. Samsung)'
    'Original-INF-Namen (Platzhalter * erlaubt, z. B. ssudbus*.inf; keine oemNN.inf, die Nummern wechseln)', 'Original INF names (wildcard * allowed, e.g. ssudbus*.inf; no oemNN.inf, the numbers change)'
    'Geräte-IDs (Teil, z. B. VID_04E8)', 'Device IDs (part, e.g. VID_04E8)'
    'Treiberpakete entfernt:            {0}', 'Driver packages removed:          {0}'
    'Löschen von Windows abgelehnt:     {0}', 'Deletion refused by Windows:      {0}'
    'Pakete von Geräten benutzt:        {0}', 'Packages used by devices:         {0}'
    'Pakete geschützt (Extension, Microsoft, Drucker, Ausnahme, neueste): {0}', 'Packages protected (extension, Microsoft, printer, exception, newest): {0}'
    'Pakete ohne Gerät entfernen (mit Sicherung)', 'Remove packages without a device (with backup)'
    'Geräte und Treiberpakete als Bericht (nur Anzeige)', 'Devices and driver packages as a report (display only)'
    'Problemgeräte', 'Problem devices'
    'Geräte mit Fehler samt Treiber entfernen (mit Sicherung)', 'Remove faulty devices with their driver (with backup)'
    'Benutze {0}', 'Using {0}'
    'Lade Win11Debloat von GitHub ...', 'Downloading Win11Debloat from GitHub ...'
    'Die Prüfsumme von Win11Debloat stimmt nicht, es wird nicht gestartet.', 'The Win11Debloat checksum does not match, it is not started.'
    'Datei sieht nicht wie PC Maintenance aus.', 'File does not look like PC Maintenance.'
)
$script:EN = New-Object 'System.Collections.Generic.Dictionary[string,string]'
for ($i = 0; $i + 1 -lt $enPaare.Count; $i += 2) { $script:EN[$enPaare[$i]] = $enPaare[$i + 1] }

# $Sprache ist der Startparameter; die aktuell benutzte Sprache steht in $script:AktSprache (eigener Name, sonst
# würde sie den Parameter überschreiben, denn Parameter liegen im Skript-Bereich).
function Windows-Sprache { try { if ((Get-UICulture).TwoLetterISOLanguageName -eq 'de') { return 'de' } } catch { }; return 'en' }
function Ermittle-Sprache($gespeichert) {   # Reihenfolge: -Sprache, gespeicherte Einstellung, Windows-Anzeigesprache
    if ($Sprache) { return $Sprache }
    if ($gespeichert -in 'de', 'en') { return $gespeichert }
    return (Windows-Sprache)
}
function T([string]$text) {
    if ($script:AktSprache -eq 'en' -and $script:EN.ContainsKey($text)) { return $script:EN[$text] }
    return $text
}
$script:AktSprache = Ermittle-Sprache $null

# Info-Seite: wird beim ersten Start im Menü gezeigt und danach unter [H]
function Zeige-Info {
    Clear-Host
    if ($script:AktSprache -eq 'en') {
        Write-Host 'PC Maintenance - how it works' -ForegroundColor White
        @(
            ''
            '  What it does'
            '    Checks and maintains Windows in separate modules: restore point, drivers, updates, programs (winget,'
            '    Chocolatey, Scoop), Office, Defender, security check, cleanup, browser cache, drives, largest folders,'
            '    network, reports, startup check, hardware inventory, battery, memory test, debloat and restart options.'
            '    Each run is saved in a history; the summary compares it with the previous run.'
            ''
            '  How to use it'
            '    1. Enter the module numbers in the menu, e.g. 3,6,11 - or S for the standard run (modules marked with *).'
            '    2. The modules run one after another; at the end you get a summary.'
            '    3. Nothing is restarted without asking you first.'
            ''
            '  Good to know'
            '    - The standard run first creates a restore point, so changes can be undone.'
            '    - Just looking: start with  Start-Wartung.bat -NurAnzeigen  (checks only, changes nothing).'
            '    - Logs: Documents\Wartung-Logs   Driver backups: Documents\Wartung-Backups'
            '    - [E] Settings: language, excluded drives, retention, report folder.'
            '    - The language follows Windows (German -> German, otherwise English). Override: -Sprache de or -Sprache en.'
            '    - [U] looks for a new version on GitHub and installs it (the old file stays as Wartung.ps1.bak).'
            '    - [H] shows this page again.'
        ) | ForEach-Object { Write-Host $_ }
    } else {
        Write-Host 'PC Maintenance - so funktioniert es' -ForegroundColor White
        @(
            ''
            '  Was es macht'
            '    Prüft und pflegt Windows in einzelnen Modulen: Wiederherstellungspunkt, Treiber, Updates, Programme (winget,'
            '    Chocolatey, Scoop), Office, Defender, Sicherheits-Check, Aufräumen, Browser-Cache, Laufwerke, größte Ordner,'
            '    Netzwerk, Berichte, Autostart-Prüfung, Hardware-Inventar, Akku, Speichertest, Entrümpeln und Neustart-Optionen.'
            '    Jeder Lauf wird im Verlauf gespeichert; die Zusammenfassung vergleicht mit dem letzten Lauf.'
            ''
            '  So benutzt du es'
            '    1. Im Menü die Nummern der Module eingeben, z. B. 3,6,11 - oder S für den Standardlauf (mit * markiert).'
            '    2. Die Module laufen nacheinander durch, am Ende kommt eine Zusammenfassung.'
            '    3. Neu gestartet wird nie, ohne vorher zu fragen.'
            ''
            '  Gut zu wissen'
            '    - Der Standardlauf legt zuerst einen Wiederherstellungspunkt an, Änderungen lassen sich so rückgängig machen.'
            '    - Nur schauen: mit  Start-Wartung.bat -NurAnzeigen  starten (prüft nur, ändert nichts).'
            '    - Protokolle: Dokumente\Wartung-Logs   Treiber-Sicherungen: Dokumente\Wartung-Backups'
            '    - [E] Einstellungen: Sprache, ausgenommene Laufwerke, Aufbewahrung, Berichtsordner.'
            '    - Die Sprache richtet sich nach Windows (Deutsch -> Deutsch, sonst Englisch). Erzwingen: -Sprache de oder -Sprache en.'
            '    - [U] sucht auf GitHub nach einer neuen Version und installiert sie (die alte Datei bleibt als Wartung.ps1.bak).'
            '    - [H] zeigt diese Seite wieder an.'
        ) | ForEach-Object { Write-Host $_ }
    }
    Write-Host ''
    [void](Read-Host (T 'Enter = weiter'))
}

# ---------------------------------------------------------------
# 1. Administratorrechte selbst anfordern (alle Parameter werden durchgereicht)
# ---------------------------------------------------------------
$istAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
            ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $istAdmin) {
    Write-Host (T 'Administratorrechte werden angefordert ...') -ForegroundColor Yellow
    $argumente = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    foreach ($k in $PSBoundParameters.Keys) {
        $v = $PSBoundParameters[$k]
        if ($v -is [switch]) { if ($v) { $argumente += "-$k" } }
        else { $argumente += "-$k"; $argumente += "`"$(($v -join ',') -replace '\\+$', '$0$0')`"" }
    }
    Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $argumente -Verb RunAs
    exit
}
try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force } catch { }
if ($ComputerName) { $ComputerName = @($ComputerName | ForEach-Object { "$_" -split '[,;\s]+' } | Where-Object { $_ }) }
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

# ---------------------------------------------------------------
# 2. Hilfsfunktionen, Protokoll, Einstellungen
# ---------------------------------------------------------------
$script:Hinweise = 0
function Schritt($t) { Write-Host ''; Write-Host "=== $t ===" -ForegroundColor Cyan }
function Unter($t)   { Write-Host "  -- $t" -ForegroundColor DarkCyan }
function Gut($t)     { Write-Host "  [OK] $t" -ForegroundColor Green }
function Info($t)    { Write-Host "  [..] $t" }
function Hinweis($t) { $script:Hinweise++; Write-Host "  [!!] $t" -ForegroundColor Yellow }
function Tabelle($objekte, $spalten) { ($objekte | Format-Table $spalten -AutoSize | Out-String -Width 200).TrimEnd() | Write-Host }
function JaNein($frage) { if ($Unbeaufsichtigt) { return $false }; return ((Read-Host "$frage $(T '(j/N)')") -match '^(j|y)') }
function ZuVersion($v) { try { [version]"$v" } catch { [version]'0.0' } }
function Sicher($name, [scriptblock]$code) { try { & $code } catch { Hinweis ((T '{0} nicht lesbar: {1}') -f $name, $_.Exception.Message) } }
function Neustart-Jetzt { try { Stop-Transcript | Out-Null } catch { }; Restart-Computer -Force; exit }

function Get-BcdValue([string]$key) {
    $out = bcdedit /enum '{current}' | Out-String
    if ($out -match "(?m)^\s*$key\s+(\S+)") { return $Matches[1] }
    return $null
}

function Initialize-WUModul {
    if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
        Info (T 'Installiere NuGet-Anbieter ...')
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force | Out-Null
    }
    if (-not (Get-Module -ListAvailable -Name PSWindowsUpdate)) {
        Info (T 'Installiere Modul PSWindowsUpdate ...')
        Install-Module -Name PSWindowsUpdate -Force -Scope AllUsers -Confirm:$false
    }
    Import-Module PSWindowsUpdate -ErrorAction Stop
}

$logOrdner = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Wartung-Logs'
try {
    New-Item -ItemType Directory -Path $logOrdner -Force | Out-Null
    $logDatei = Join-Path $logOrdner ("Wartung_{0:yyyy-MM-dd_HH-mm}.log" -f (Get-Date))
    Start-Transcript -Path $logDatei -Force | Out-Null
} catch { $logDatei = $null }
$backupOrdner = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Wartung-Backups'

# Einstellungen: Sprache, ausgenommene Laufwerke (dauerhaft + per Parameter), Aufbewahrung und letzter Lauf in einer JSON-Datei
$cfgDatei = Join-Path $logOrdner 'einstellungen.json'
$verlaufDatei = Join-Path $logOrdner 'verlauf.json'
function Normalisiere-Laufwerke($liste) {   # "E", "e:", "E:\", "E,F" -> 'E','F'
    return @(@($liste) | ForEach-Object { "$_" -split '[,;\s]+' } | Where-Object { $_ } |
             ForEach-Object { $_.Trim().TrimEnd('\').TrimEnd(':').ToUpper() } |
             Where-Object { $_ -match '^[A-Z]$' } | Select-Object -Unique)
}
function Lade-Cfg {
    $c = @{ Ausgenommen = @(); Letzter = $null; Module = $null; LogTage = 30; BackupAnzahl = 2; BackupTage = 90; TreiberStand = $null; BerichtOrdner = $null; Sprache = $null; InfoGezeigt = $false
            UpdatePruefung = $true; UpdateGeprueft = $null; UpdateVerfuegbar = $null
            TreiberBackupOrdner = $null; TreiberAusnahmeAnbieter = @(); TreiberAusnahmePakete = @(); TreiberAusnahmeIds = @(); EntfernteProblemgeraete = @() }
    try {
        $j = Get-Content $cfgDatei -Raw -ErrorAction Stop | ConvertFrom-Json
        $c.Ausgenommen = @(Normalisiere-Laufwerke $j.Ausgenommen); $c.Letzter = $j.Letzter; $c.Module = $j.Module
        $c.TreiberStand = $j.TreiberStand; $c.BerichtOrdner = $j.BerichtOrdner
        if ($j.Sprache -in 'de', 'en') { $c.Sprache = $j.Sprache }
        $c.InfoGezeigt = [bool]$j.InfoGezeigt
        if ($null -ne $j.UpdatePruefung) { $c.UpdatePruefung = [bool]$j.UpdatePruefung }
        $c.UpdateGeprueft = $j.UpdateGeprueft; $c.UpdateVerfuegbar = $j.UpdateVerfuegbar
        if ("$($j.TreiberBackupOrdner)".Trim()) { $c.TreiberBackupOrdner = "$($j.TreiberBackupOrdner)".Trim() }
        foreach ($n in 'TreiberAusnahmeAnbieter', 'TreiberAusnahmePakete', 'TreiberAusnahmeIds', 'EntfernteProblemgeraete') {
            $c[$n] = @(@($j.$n) | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
        }
        foreach ($n in 'LogTage', 'BackupAnzahl', 'BackupTage') {
            $w = 0
            if ($null -ne $j.$n -and [int]::TryParse("$($j.$n)", [ref]$w) -and $w -ge 1) { $c[$n] = $w }
        }
    } catch {
        if (Test-Path -LiteralPath $cfgDatei) {   # Datei da, aber unlesbar: melden und beiseitelegen, damit nichts still verloren geht
            $defekt = "$cfgDatei.defekt"
            try { Copy-Item -LiteralPath $cfgDatei -Destination $defekt -Force -ErrorAction Stop } catch { $defekt = $null }
            Hinweis ((T 'Einstellungsdatei unlesbar, es gelten die Standardwerte (ausgenommene Laufwerke prüfen!): {0}') -f $cfgDatei)
            if ($defekt) { Info ((T 'Kopie der alten Datei: {0}') -f $defekt) }
        }
    }
    return $c
}
function Speichere-Cfg { try { $script:Cfg | ConvertTo-Json | Set-Content $cfgDatei -Encoding UTF8 -ErrorAction Stop; return $true } catch { return $false } }
function Aktualisiere-Ausnahmen { $script:Aus = @(Normalisiere-Laufwerke (@($script:Cfg.Ausgenommen) + @($LaufwerkeAusschliessen))) }
function Ist-Ausgeschlossen($buchstabe) {
    $b = "$buchstabe".Trim().TrimEnd(':').ToUpper()
    return [bool]($b -and ($script:Aus -contains $b))
}
function Letzter-Lauf {
    if (-not $script:Cfg.Letzter) { return (T 'noch nie') }
    try {
        $t = ((Get-Date) - [datetime]$script:Cfg.Letzter).TotalDays
        $wann = if ($t -lt 1) { T 'heute' } elseif ($t -lt 2) { T 'gestern' } else { (T 'vor {0:N0} Tagen') -f $t }
        return "$wann ($($script:Cfg.Module))"
    } catch { return (T 'unbekannt') }
}
$script:Cfg = Lade-Cfg
if ($script:Cfg.TreiberBackupOrdner) { $backupOrdner = $script:Cfg.TreiberBackupOrdner }   # eigenes Sicherungsziel (z. B. E:\Treiber-Sicherungen)
$script:AktSprache = Ermittle-Sprache $script:Cfg.Sprache
Aktualisiere-Ausnahmen

# Gültige Treiber-Sicherung = ZIP mit Inhalt oder Ordner mit mindestens einer .inf-Datei
function Ist-GueltigeSicherung($b) {
    if ($b.PSIsContainer) { return [bool](Get-ChildItem -LiteralPath $b.FullName -Recurse -File -Filter '*.inf' -ErrorAction SilentlyContinue | Select-Object -First 1) }
    return ($b.Extension -eq '.zip' -and $b.Length -gt 0)
}
function Ordner-Groesse($pfad) {
    try { return [long](Get-ChildItem -LiteralPath $pfad -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum } catch { return [long]0 }
}
# Löscht alte Logs und alte Treiber-Sicherungen nach den Aufbewahrungs-Einstellungen.
# Logs: mindestens die 3 neuesten bleiben. Sicherungen: die neueste bleibt immer, der Rest nur bis max. Anzahl und Alter.
function Pflege-Archive([switch]$Still) {
    $frei = [long]0; $anzLogs = 0; $anzBackups = 0
    try {
        $grenzeLog = (Get-Date).AddDays(-1 * [int]$script:Cfg.LogTage)
        $logs = @(Get-ChildItem $logOrdner -Filter 'Wartung_*.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
        foreach ($l in @($logs | Select-Object -Skip 3 | Where-Object { $_.LastWriteTime -lt $grenzeLog })) {
            $frei += $l.Length
            Remove-Item -LiteralPath $l.FullName -Force -ErrorAction SilentlyContinue
            $anzLogs++
        }
        $grenzeBk = (Get-Date).AddDays(-1 * [int]$script:Cfg.BackupTage)
        $alle = @(Get-ChildItem $backupOrdner -Filter 'Treiber_*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
        foreach ($b in @($alle | Where-Object { -not (Ist-GueltigeSicherung $_) })) {   # Reste misslungener Sicherungen
            Remove-Item -LiteralPath $b.FullName -Recurse -Force -ErrorAction SilentlyContinue
            $anzBackups++
        }
        $bk = @($alle | Where-Object { Ist-GueltigeSicherung $_ })
        $i = 0
        foreach ($b in $bk) {
            $i++
            if ($i -eq 1) { continue }   # die neueste Sicherung bleibt immer
            if ($i -gt [int]$script:Cfg.BackupAnzahl -or $b.LastWriteTime -lt $grenzeBk) {
                $frei += $(if ($b.PSIsContainer) { Ordner-Groesse $b.FullName } else { $b.Length })
                Remove-Item -LiteralPath $b.FullName -Recurse -Force -ErrorAction SilentlyContinue
                $anzBackups++
            }
        }
    } catch { Hinweis ((T 'Archiv-Pflege: {0}') -f $_.Exception.Message) }
    if ($anzLogs + $anzBackups -gt 0) {
        Info ((T 'Archiv-Pflege: {0} alte Logs und {1} alte Treiber-Sicherungen gelöscht ({2:N1} MB frei).') -f $anzLogs, $anzBackups, ($frei / 1MB))
    } elseif (-not $Still) { Info (T 'Archiv-Pflege: nichts Altes zu löschen.') }
}
if (-not $NurAnzeigen) { Pflege-Archive -Still }

# Status-Abfrage: läuft lokal oder per Invoke-Command auf anderen PCs (deshalb vollständig in sich geschlossen, nur lesend).
# Die Warntexte kommen als Parameter mit, weil T auf einem anderen PC nicht vorhanden ist.
$script:Schwellen = @{ FreiProzent = 15; FreiGB = 20; UptimeTage = 14; LaufTage = 45 }
$script:StatusBlock = {
    param($schwelleProzent, $schwelleGB, $maxUptimeTage, $txt)
    $w = New-Object System.Collections.Generic.List[string]
    $os = Get-CimInstance Win32_OperatingSystem
    $up = (Get-Date) - $os.LastBootUpTime
    if ($up.TotalDays -gt $maxUptimeTage) { $w.Add(($txt.Uptime -f $up.TotalDays)) }
    $lw = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object {
        $prozent = if ($_.Size) { [math]::Round(100 * $_.FreeSpace / $_.Size, 1) } else { 0 }
        $gb = [math]::Round($_.FreeSpace / 1GB, 1)
        if ($prozent -lt $schwelleProzent -or $gb -lt $schwelleGB) { $w.Add(($txt.Voll -f $_.DeviceID, $gb, $prozent)) }
        [pscustomobject]@{ Laufwerk = $_.DeviceID; GesamtGB = [math]::Round($_.Size / 1GB, 1); FreiGB = $gb; FreiProzent = $prozent }
    })
    $platten = @()
    try {
        $platten = @(Get-PhysicalDisk -ErrorAction Stop | ForEach-Object {
            $z = $null; try { $z = $_ | Get-StorageReliabilityCounter -ErrorAction Stop } catch { }
            $temp = $null; $wear = $null
            if ($z) { $temp = $z.Temperature; $wear = $z.Wear }
            if ($_.HealthStatus -ne 'Healthy') { $w.Add(($txt.Zustand -f $_.FriendlyName, $_.HealthStatus)) }
            if ($temp -and $temp -gt 60) { $w.Add(($txt.Heiss -f $_.FriendlyName, $temp)) }
            if ($wear -and $wear -gt 80) { $w.Add(($txt.Verschleiss -f $_.FriendlyName, $wear)) }
            [pscustomobject]@{ Name = $_.FriendlyName; Typ = $_.MediaType; Zustand = $_.HealthStatus; TempC = $temp; VerschleissProzent = $wear }
        })
    } catch { }
    [pscustomobject]@{
        Computer = $env:COMPUTERNAME; Zeit = (Get-Date).ToString('yyyy-MM-dd HH:mm'); Windows = ('{0} {1}' -f $os.Caption, $os.Version)
        UptimeTage = [math]::Round($up.TotalDays, 1); Laufwerke = $lw; Platten = $platten; Warnungen = @($w)
    }
}
function Hole-Status([string]$pc) {
    $sw = $script:Schwellen
    $txt = @{
        Uptime      = T 'Seit {0:N0} Tagen kein Neustart (Updates werden oft erst danach fertig).'
        Voll        = T 'Laufwerk {0} fast voll: {1} GB frei ({2} %).'
        Zustand     = T 'Datenträger {0}: Zustand {1}. Backup machen!'
        Heiss       = T 'Datenträger {0} ist heiß: {1} °C.'
        Verschleiss = T 'Datenträger {0}: Verschleiß {1} %.'
    }
    if ($pc) { return (Invoke-Command -ComputerName $pc -ScriptBlock $script:StatusBlock -ArgumentList $sw.FreiProzent, $sw.FreiGB, $sw.UptimeTage, $txt -ErrorAction Stop) }
    $s = & $script:StatusBlock $sw.FreiProzent $sw.FreiGB $sw.UptimeTage $txt
    try {
        if ($script:Cfg.Letzter -and ((Get-Date) - [datetime]$script:Cfg.Letzter).TotalDays -gt $sw.LaufTage) {
            $s.Warnungen = @($s.Warnungen) + ((T 'Die letzte Wartung ist über {0} Tage her.') -f $sw.LaufTage)
        }
    } catch { }
    return $s
}
function Zeige-Status($s) {
    Info ((T '{0}: {1}, letzter Neustart vor {2} Tagen') -f $s.Computer, $s.Windows, $s.UptimeTage)
    Tabelle @($s.Laufwerke) @(
        @{ n = (T 'Laufwerk'); e = { $_.Laufwerk } }, @{ n = (T 'Gesamt GB'); e = { $_.GesamtGB } },
        @{ n = (T 'Frei GB'); e = { $_.FreiGB } }, @{ n = (T 'Frei %'); e = { $_.FreiProzent } })
    if (@($s.Platten).Count -gt 0) {
        Tabelle @($s.Platten) @(
            @{ n = (T 'Name'); e = { $_.Name } }, @{ n = (T 'Typ'); e = { $_.Typ } }, @{ n = (T 'Zustand'); e = { $_.Zustand } },
            @{ n = (T 'Temp. °C'); e = { $_.TempC } }, @{ n = (T 'Verschleiß %'); e = { $_.VerschleissProzent } })
    }
    if (@($s.Warnungen).Count -eq 0) { Gut (T 'Keine Warnungen.') } else { foreach ($x in @($s.Warnungen)) { Hinweis $x } }
}
function Berichtsordner {
    if ($BerichtOrdner) { return $BerichtOrdner }
    if ($script:Cfg.BerichtOrdner) { return $script:Cfg.BerichtOrdner }
    try {   # läuft das Skript von einem USB-Stick, landen die Berichte direkt auf dem Stick
        if ($PSScriptRoot -and ([IO.DriveInfo]::new([IO.Path]::GetPathRoot($PSScriptRoot))).DriveType -eq 'Removable') { return (Join-Path $PSScriptRoot 'Wartung-Berichte') }
    } catch { }
    return (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Wartung-Berichte')
}
function Schreibe-Bericht($s) {
    $ordner = Berichtsordner
    New-Item -ItemType Directory -Path $ordner -Force -ErrorAction Stop | Out-Null
    $basis = Join-Path $ordner ('{0}_{1:yyyy-MM-dd}' -f $s.Computer, (Get-Date))
    $sich = @(); $verlauf = @()
    if ($s.Computer -eq $env:COMPUTERNAME) {   # nur für diesen PC: Sicherheits-Check und Verlauf ergänzen
        $sich = @(Hole-Sicherheit)
        $verlauf = @(Lade-Verlauf | Where-Object { $_.Computer -eq $s.Computer } | Select-Object -Last 10)
        $s | Add-Member -NotePropertyName Sicherheit -NotePropertyValue $sich -Force
        $s | Add-Member -NotePropertyName Verlauf -NotePropertyValue $verlauf -Force
    }
    $s | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath "$basis.json" -Encoding UTF8 -ErrorAction Stop
    $e = { param($t) [Net.WebUtility]::HtmlEncode("$t") }
    $h = New-Object System.Text.StringBuilder
    [void]$h.AppendLine("<!DOCTYPE html><html lang='$($script:AktSprache)'><head><meta charset='utf-8'><title>PC Maintenance $(& $e $s.Computer)</title><style>body{font-family:Segoe UI,Arial,sans-serif;margin:2em}table{border-collapse:collapse;margin-bottom:1em}td,th{border:1px solid #bbb;padding:4px 10px;text-align:left}.w{color:#b00}.ok{color:#070}.g{color:#a60}.grau{color:#777}</style></head><body>")
    [void]$h.AppendLine("<h1>$(& $e $s.Computer)</h1><p>$(& $e $s.Windows)<br>$(& $e (T 'Stand')): $(& $e $s.Zeit), $(& $e ((T 'letzter Neustart vor {0} Tagen') -f $s.UptimeTage))</p><h2>$(& $e (T 'Warnungen'))</h2>")
    if (@($s.Warnungen).Count -eq 0) { [void]$h.AppendLine("<p class='ok'>$(& $e (T 'Keine Warnungen.'))</p>") }
    else { [void]$h.AppendLine('<ul>'); foreach ($x in @($s.Warnungen)) { [void]$h.AppendLine("<li class='w'>$(& $e $x)</li>") }; [void]$h.AppendLine('</ul>') }
    [void]$h.AppendLine("<h2>$(& $e (T 'Laufwerke'))</h2><table><tr><th>$(& $e (T 'Laufwerk'))</th><th>$(& $e (T 'Gesamt GB'))</th><th>$(& $e (T 'Frei GB'))</th><th>$(& $e (T 'Frei %'))</th></tr>")
    foreach ($l in @($s.Laufwerke)) { [void]$h.AppendLine("<tr><td>$(& $e $l.Laufwerk)</td><td>$(& $e $l.GesamtGB)</td><td>$(& $e $l.FreiGB)</td><td>$(& $e $l.FreiProzent)</td></tr>") }
    [void]$h.AppendLine("</table><h2>$(& $e (T 'Datenträger'))</h2><table><tr><th>$(& $e (T 'Name'))</th><th>$(& $e (T 'Typ'))</th><th>$(& $e (T 'Zustand'))</th><th>$(& $e (T 'Temp. °C'))</th><th>$(& $e (T 'Verschleiß %'))</th></tr>")
    foreach ($d in @($s.Platten)) { [void]$h.AppendLine("<tr><td>$(& $e $d.Name)</td><td>$(& $e $d.Typ)</td><td>$(& $e $d.Zustand)</td><td>$(& $e $d.TempC)</td><td>$(& $e $d.VerschleissProzent)</td></tr>") }
    [void]$h.AppendLine('</table>')
    if ($sich.Count -gt 0) {
        $klasse = @{ Gruen = 'ok'; Gelb = 'g'; Rot = 'w'; Grau = 'grau' }
        [void]$h.AppendLine("<h2>$(& $e (T 'Sicherheit'))</h2><table><tr><th>$(& $e (T 'Bereich'))</th><th>$(& $e (T 'Status'))</th><th>$(& $e (T 'Detail'))</th></tr>")
        foreach ($z in $sich) { [void]$h.AppendLine("<tr><td>$(& $e $z.Bereich)</td><td class='$($klasse[$z.Ampel])'>$(& $e (Ampel-Wort $z.Ampel))</td><td>$(& $e $z.Detail)</td></tr>") }
        [void]$h.AppendLine('</table>')
    }
    if ($verlauf.Count -gt 0) {
        [void]$h.AppendLine("<h2>$(& $e (T 'Verlauf (letzte Läufe)'))</h2><table><tr><th>$(& $e (T 'Zeit'))</th><th>$(& $e (T 'Module'))</th><th>$(& $e (T 'Hinweise'))</th><th>$(& $e (T 'Frei GB'))</th></tr>")
        foreach ($v in $verlauf) {
            $frei = (@($v.Laufwerke) | ForEach-Object { "$($_.Laufwerk) $($_.FreiGB)" }) -join ', '
            [void]$h.AppendLine("<tr><td>$(& $e $v.Zeit)</td><td>$(& $e $v.Module)</td><td>$(& $e $v.Hinweise)</td><td>$(& $e $frei)</td></tr>")
        }
        [void]$h.AppendLine('</table>')
    }
    [void]$h.AppendLine('</body></html>')
    Set-Content -LiteralPath "$basis.html" -Value $h.ToString() -Encoding UTF8 -ErrorAction Stop
    return $basis
}

$script:Zaehler = @{ Entfernt = 0; Behalten = 0; Geister = 0; InBenutzung = 0; Geschuetzt = 0 }
$script:NeustartEmpfohlen = $false
$script:Ergebnis = @()

# ---------------------------------------------------------------
# 3. Modulliste: Id, Name, Beschreibung, Standardlauf, nur interaktiv
#    Name und Beschreibung stehen auf Deutsch; angezeigt werden sie über T (englische Fassung in $enPaare).
# ---------------------------------------------------------------
$script:Registry = @(
    @('Restore',       'Wiederherstellungspunkt',  'Punkt anlegen, bevor etwas geändert wird',    $true),
    @('TreiberBackup', 'Treiber-Sicherung',        'Alle Fremdtreiber nach Dokumente exportieren', $false),
    @('Treiber',       'Treiber aufräumen',        'Pakete ohne Gerät entfernen (mit Sicherung)',  $true),
    @('TreiberUpdate', 'Treiber-Updates',          'Neue Treiber über Windows Update',             $true),
    @('TreiberInventur', 'Treiber-Inventur',       'Geräte und Treiberpakete als Bericht (nur Anzeige)', $false),
    @('Problemgeraete', 'Problemgeräte',           'Geräte mit Fehler samt Treiber entfernen (mit Sicherung)', $false, $true),
    @('WinUpdate',     'Windows-Updates',          'Software-Updates über Windows Update',         $false),
    @('WUReparatur',   'Windows Update reparieren', 'Update-Dienste und Update-Cache zurücksetzen', $false, $true),
    @('Winget',        'Programme (winget)',       'Programme, Store-Apps, Chocolatey/Scoop aktualisieren', $true),
    @('Office',        'Microsoft 365 / Office',   'Office-Update anstoßen',                       $true),
    @('Defender',      'Defender',                 'Signaturen + Schnellscan',                     $false),
    @('Sicherheit',    'Sicherheits-Check',        'Firewall, UAC, BitLocker, Defender, Secure Boot, TPM', $true),
    @('Aufraeumen',    'Aufräumen',                'Temp, Komponentenspeicher, Papierkorb',        $false),
    @('Browser',       'Browser-Cache',            'Cache von Edge, Chrome, Brave, Firefox leeren', $false),
    @('Archiv',        'Archiv-Pflege',            'Alte Logs und Treiber-Sicherungen löschen',    $false),
    @('Warnungen',     'Warnungen',                'Speicher, Datenträger, Neustart, Wartungs-Alter', $true),
    @('Export',        'Bericht exportieren',      'Status als HTML + JSON speichern (z. B. USB-Stick)', $false),
    @('Supportpaket',  'Support-Paket',            'Logs, Bericht, Systemdaten als ZIP für Helfer', $false),
    @('Integritaet',   'Systemdateien (DISM/SFC)', 'Windows-Abbild und Systemdateien prüfen',      $false),
    @('Laufwerke',     'Laufwerke',                'Health/SMART, Belegung, chkdsk, TRIM',         $false),
    @('GrosseOrdner',  'Größte Ordner',            'Was belegt das Systemlaufwerk? (nur Anzeige)', $false),
    @('Netzwerk',      'Netzwerk',                 'DNS leeren, Test, optional Reset',             $false),
    @('Bericht',       'Systembericht',            'Uptime, RAM, Autostart, Fehler, Abstürze',     $false),
    @('Autostart',     'Autostart prüfen',         'Fehlende Dateien und Signaturen',              $false),
    @('Inventar',      'Hardware-Inventar',        'Board, BIOS, CPU, RAM-Riegel, GPU, TPM',       $false),
    @('Akku',          'Akku-Bericht',             'Akku-Zustand und Windows-Akkubericht (Laptops)', $false),
    @('Speichertest',  'Speichertest',             'Arbeitsspeicher mit Windows-Speicherdiagnose prüfen', $false, $true),
    @('Debloat',       'Windows entrümpeln',       'Win11Debloat: Apps, Telemetrie, Werbung',      $false, $true),
    @('Startoptionen', 'Neustart-Optionen',        'Safe Mode, UEFI/BIOS, anderes System', $false, $true)
) | ForEach-Object {
    [pscustomobject]@{ Id = $_[0]; Name = $_[1]; Info = $_[2]; Standard = [bool]$_[3]; Interaktiv = [bool]$_[4]; Funktion = "Modul-$($_[0])" }
}

# ---------------------------------------------------------------
# 4. Module
# ---------------------------------------------------------------
function Modul-Restore {
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    try {
        Enable-ComputerRestore -Drive "$env:SystemDrive\" -ErrorAction Stop
        $warnung = $null
        Checkpoint-Computer -Description (T 'Vor Wartung') -RestorePointType MODIFY_SETTINGS -ErrorAction Stop -WarningAction SilentlyContinue -WarningVariable warnung
        if ($warnung) {   # z. B. "innerhalb der letzten 1440 Minuten wurde bereits ein Punkt erstellt"
            Hinweis ((T 'Kein neuer Wiederherstellungspunkt angelegt: {0}') -f (@($warnung)[0]))
            Info (T 'Windows legt standardmäßig nur einen Punkt je 24 Stunden an.')
        } else { Gut (T 'Wiederherstellungspunkt angelegt.') }
    } catch {
        Hinweis ((T 'Konnte keinen Wiederherstellungspunkt anlegen: {0}') -f $_.Exception.Message)
        Info (T 'Windows legt standardmäßig nur einen Punkt je 24 Stunden an.')
    }
}

function Modul-TreiberBackup {
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    # Fingerabdruck des Treiberbestands: unverändert seit der letzten Sicherung = keine neue Sicherung nötig
    $stand = $null
    try {
        $pk = @(Get-WindowsDriver -Online -ErrorAction Stop)
        $text = (@($pk | ForEach-Object { '{0}|{1}|{2}' -f $_.Driver, $_.Version, $_.Date } | Sort-Object) -join ';')
        $sha = [Security.Cryptography.SHA256]::Create()
        $stand = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text))).Replace('-', '')
    } catch { }
    $letzte = Get-ChildItem $backupOrdner -Filter 'Treiber_*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending |
              Where-Object { Ist-GueltigeSicherung $_ } | Select-Object -First 1
    if ($stand -and $letzte -and $script:Cfg.TreiberStand -eq $stand -and -not $BackupErzwingen) {
        Gut ((T 'Treiberbestand unverändert, die Sicherung vom {0} reicht. Keine neue angelegt (erzwingen: -BackupErzwingen).') -f $letzte.LastWriteTime.ToString((T 'dd.MM.yyyy HH:mm')))
        return
    }
    $ziel = Join-Path $backupOrdner ('Treiber_{0:yyyy-MM-dd_HH-mm}' -f (Get-Date))
    try {   # misslingt der Export, wird der Rest gelöscht und der Fehler weitergegeben (dann löscht Modul-Treiber nichts)
        New-Item -ItemType Directory -Path $ziel -Force -ErrorAction Stop | Out-Null
        Info ((T 'Exportiere nach {0} ...') -f $ziel)
        Export-WindowsDriver -Online -Destination $ziel -ErrorAction Stop | Out-Null
        $dateien = @(Get-ChildItem $ziel -Recurse -File)
        if (-not ($dateien | Where-Object { $_.Extension -eq '.inf' })) { throw (T 'Treiber-Export ist leer.') }
    } catch {
        Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue
        throw
    }
    $mbRoh = ($dateien | Measure-Object Length -Sum).Sum / 1MB
    $zip = "$ziel.zip"
    try {   # als ZIP packen spart Platz (der Ordner wird danach gelöscht); bei Fehler bleibt der Ordner
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::CreateFromDirectory($ziel, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
        if ((Get-Item -LiteralPath $zip).Length -le 0) { throw (T 'ZIP ist leer.') }
        Remove-Item -LiteralPath $ziel -Recurse -Force
        $ziel = $zip
        Gut ((T 'Treiber gesichert: {0:N1} MB als ZIP {1:N1} MB. Wiederherstellen: ZIP entpacken, dann pnputil /add-driver *.inf /subdirs /install') -f $mbRoh, ((Get-Item -LiteralPath $zip).Length / 1MB))
    } catch {
        Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue
        Gut ((T 'Treiber gesichert ({0:N1} MB, ZIP nicht möglich: {1}). Wiederherstellen: pnputil /add-driver *.inf /subdirs /install') -f $mbRoh, $_.Exception.Message)
    }
    if ($stand) { $script:Cfg.TreiberStand = $stand; [void](Speichere-Cfg) }
    Pflege-Archive -Still   # alte Sicherungen nach den Aufbewahrungs-Einstellungen entfernen
}

function Modul-Archiv {
    Info ((T 'Aufbewahrung: Logs {0} Tage (die 3 neuesten bleiben), Treiber-Sicherungen max. {1} Stück bzw. {2} Tage (die neueste bleibt immer).') -f $script:Cfg.LogTage, $script:Cfg.BackupAnzahl, $script:Cfg.BackupTage)
    Info (T 'Ändern im Menü unter [E] Einstellungen.')
    $orte = @(
        [pscustomobject]@{ Ordner = 'Wartung-Logs';    Pfad = $logOrdner },
        [pscustomobject]@{ Ordner = 'Wartung-Backups'; Pfad = $backupOrdner },
        [pscustomobject]@{ Ordner = (T 'Win11Debloat (wird nicht automatisch gelöscht)'); Pfad = (Join-Path $env:LOCALAPPDATA 'Win11Debloat') }
    )
    $zeilen = @($orte | ForEach-Object {
        $da = Test-Path -LiteralPath $_.Pfad
        [pscustomobject]@{
            Ordner = $_.Ordner
            Dateien = if ($da) { @(Get-ChildItem -LiteralPath $_.Pfad -Recurse -File -Force -ErrorAction SilentlyContinue).Count } else { 0 }
            GroesseMB = if ($da) { [math]::Round((Ordner-Groesse $_.Pfad) / 1MB, 1) } else { 0 }
        }
    })
    Tabelle $zeilen @(@{ n = (T 'Ordner'); e = { $_.Ordner } }, @{ n = (T 'Dateien'); e = { $_.Dateien } }, @{ n = (T 'Größe MB'); e = { $_.GroesseMB } })
    if ($NurAnzeigen) { Info (T 'Nur anzeigen: nichts gelöscht.'); return }
    Pflege-Archive
}

function Modul-Warnungen { Zeige-Status (Hole-Status '') }

function Modul-Export {
    $s = Hole-Status ''
    try { $basis = Schreibe-Bericht $s; Gut ((T 'Bericht gespeichert: {0}.html (und .json)') -f $basis) }
    catch { Hinweis ((T 'Bericht nicht gespeichert: {0}') -f $_.Exception.Message) }
}


# ---------------------------------------------------------------
# Treiber: Inventur, Bewertung und Löschen (gemeinsam für "Treiber aufräumen", "Treiber-Inventur", "Problemgeräte")
# Grundsätze: Löschlisten immer frisch aus der aktuellen Inventur (oem-Nummern wechseln), pnputil nur über den
# Exit-Code auswerten (Texte sind übersetzt), vor jedem Löschen eine gültige Treiber-Sicherung.
# ---------------------------------------------------------------
function Treiber-Datum($d) {
    # DISM und INF-Dateien liefern Datumsangaben teils als Text im US-Format (Monat/Tag/Jahr). DateTime bleibt unverändert.
    if ($d -is [datetime]) { return $d }
    $s = "$d".Trim()
    if (-not $s) { return $null }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $dt = [datetime]::MinValue
    $teil = ($s -split '\s+')[0]
    if ([datetime]::TryParseExact($teil, [string[]]@('M/d/yyyy', 'MM/dd/yyyy', 'yyyy-MM-dd', 'yyyyMMdd'), $inv, [Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
    if ([datetime]::TryParse($s, $inv, [Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt }
    return $null
}
function Iso-Datum($d) { $x = Treiber-Datum $d; if ($x) { return $x.ToString('yyyy-MM-dd') }; return '' }

function Passt-Teil([string]$wert, $liste) {   # Teil des Textes, ohne Groß/klein
    foreach ($m in @($liste)) { if ("$m".Trim() -and $wert.IndexOf("$m".Trim(), [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
    return $false
}
function Passt-Muster([string]$wert, $liste) {   # Dateiname mit Platzhaltern (*, ?)
    foreach ($m in @($liste)) { if ("$m".Trim() -and $wert -like "$m".Trim()) { return $true } }
    return $false
}

function Lese-Nummern([string]$eingabe, [int]$max) {   # "1,3-5" / "a" = alle
    $e = "$eingabe".Trim().ToLower()
    if (-not $e) { return @() }
    if ($e -in 'a', 'alle', 'all') { return @(1..$max) }
    $r = @()
    foreach ($t in ($e -split '[,;\s]+' | Where-Object { $_ })) {
        if ($t -match '^(\d+)-(\d+)$') { $r += @([int]$Matches[1]..[int]$Matches[2]) }
        elseif ($t -match '^\d+$') { $r += [int]$t }
    }
    return @($r | Where-Object { $_ -ge 1 -and $_ -le $max } | Select-Object -Unique)
}

function Geraete-Fehlertext($code) {
    switch ([int]$code) {
        0       { return '' }
        10      { return (T 'startet nicht (Code 10)') }
        22      { return (T 'deaktiviert (Code 22)') }
        28      { return (T 'kein Treiber (Code 28)') }
        31      { return (T 'funktioniert nicht (Code 31)') }
        39      { return (T 'Treiber beschädigt oder fehlt (Code 39)') }
        43      { return (T 'hat einen Fehler gemeldet (Code 43)') }
        52      { return (T 'Signatur nicht prüfbar (Code 52)') }
        default { return ((T 'Code {0}') -f $code) }
    }
}

# Alle Geräte (auch nicht angeschlossene) mit ihrem Treiberpaket, dazu alle Pakete von Drittanbietern.
# Schnellweg über die Registrierung (Enum -> Driver -> Class\...\InfPath); nur wenn das nicht lesbar ist,
# Get-PnpDeviceProperty (deutlich langsamer). Keine Zwischenspeicherung: oem-Nummern können sich ändern.
function Hole-TreiberInventur {
    $alle = @(Get-PnpDevice -ErrorAction Stop)
    $cache = @{}
    $geraete = New-Object System.Collections.Generic.List[object]
    $titel = T 'Treiber-Inventur'
    $i = 0
    foreach ($d in $alle) {
        $i++
        if ($i % 25 -eq 1 -or $i -eq $alle.Count) {
            Write-Progress -Activity $titel -Status ((T 'Gerät {0} von {1}') -f $i, $alle.Count) -PercentComplete ([int](100 * $i / $alle.Count))
        }
        $inf = $null
        $gelesen = $false
        try {
            $key = Get-Item -LiteralPath ('HKLM:\SYSTEM\CurrentControlSet\Enum\' + $d.InstanceId) -ErrorAction Stop
            $drv = $key.GetValue('Driver')
            $gelesen = $true
            if ($drv) {
                if (-not $cache.ContainsKey($drv)) {
                    $ck = Get-Item -LiteralPath ('HKLM:\SYSTEM\CurrentControlSet\Control\Class\' + $drv) -ErrorAction SilentlyContinue
                    $cache[$drv] = $(if ($ck) { $ck.GetValue('InfPath') } else { $null })
                }
                $inf = $cache[$drv]
            }
        } catch { }
        if (-not $gelesen) {
            try { $inf = (Get-PnpDeviceProperty -InstanceId $d.InstanceId -KeyName 'DEVPKEY_Device_DriverInfPath' -ErrorAction Stop).Data } catch { }
        }
        $da = $(if ($null -ne $d.Present) { [bool]$d.Present } else { "$($d.Status)" -ne 'Unknown' })
        $geraete.Add([pscustomobject]@{
            Klasse = "$($d.Class)"; Name = "$($d.FriendlyName)"; Status = "$($d.Status)"; Da = $da
            Code = $d.ConfigManagerErrorCode; Paket = "$inf".ToLower(); Id = "$($d.InstanceId)"
        })
    }
    Write-Progress -Activity $titel -Completed
    $pakete = @(Get-WindowsDriver -Online -ErrorAction Stop)
    return [pscustomobject]@{ Geraete = $geraete.ToArray(); Pakete = $pakete }
}

function Treiber-Familie($p) {
    # Gleicher Anbieter + Klasse + Namensmuster. Ziffern im INF-Namen zählen nicht, "amdwin-" auch nicht:
    # so landen AMD-Builds wie u0206168.inf und amdwin-u0412345.inf in derselben Familie.
    $name = (Split-Path "$($p.OriginalFileName)" -Leaf).ToLower() -replace '^amdwin-', '' -replace '\d+', '#'
    return ('{0}|{1}|{2}' -f "$($p.ProviderName)".ToLower(), "$($p.ClassName)".ToLower(), $name)
}

# Stufe je Paket: Auto (ohne jedes Gerät), Frage (nur nicht angeschlossene Geräte), Nie (Grund steht dabei).
function Bewerte-Treiberpakete($inv) {
    $schutzKlassen = 'Printer', 'PrintQueue', 'Image'
    $schutzAnbieter = @('canon', 'hewlett', 'hp inc', 'epson', 'brother', 'lexmark', 'ricoh', 'xerox', 'kyocera', 'konica', 'oki')
    $druckerInfs = @()
    try {
        $dt = Get-PrinterDriver -ErrorAction Stop
        $druckerInfs = @($dt | Where-Object InfPath | ForEach-Object { (Split-Path $_.InfPath -Leaf).ToLower() })
        $schutzAnbieter += @($dt | Where-Object { $_.Manufacturer -and $_.Manufacturer -notmatch '^Microsoft' } | ForEach-Object { $_.Manufacturer.ToLower() })
    } catch { }
    $ausAnbieter = @($script:Cfg.TreiberAusnahmeAnbieter | Where-Object { $_ })
    $ausPakete = @($script:Cfg.TreiberAusnahmePakete | Where-Object { $_ })
    $ausIds = @($script:Cfg.TreiberAusnahmeIds | Where-Object { $_ })

    $nachPaket = @{}
    foreach ($g in $inv.Geraete) {
        if ($g.Paket -notmatch '^oem\d+\.inf$') { continue }
        if (-not $nachPaket.ContainsKey($g.Paket)) { $nachPaket[$g.Paket] = New-Object System.Collections.Generic.List[object] }
        $nachPaket[$g.Paket].Add($g)
    }
    $liste = @(foreach ($p in $inv.Pakete) {
        $k = "$($p.Driver)".ToLower()
        $g = @(if ($nachPaket.ContainsKey($k)) { $nachPaket[$k] })
        $original = Split-Path "$($p.OriginalFileName)" -Leaf
        $anbieter = "$($p.ProviderName)"
        $drucker = ($schutzKlassen -contains $p.ClassName) -or ($druckerInfs -contains $original.ToLower()) -or
                   [bool]($schutzAnbieter | Where-Object { $_ -and $anbieter.ToLower().Contains($_) })
        $ausnahme = (Passt-Teil $anbieter $ausAnbieter) -or (Passt-Muster $original $ausPakete) -or
                    [bool]($g | Where-Object { Passt-Teil $_.Id $ausIds })
        [pscustomobject]@{
            Paket = $k; Original = $original; Anbieter = $anbieter; Klasse = "$($p.ClassName)"; Version = "$($p.Version)"
            Datum = (Iso-Datum $p.Date); DatumWert = (Treiber-Datum $p.Date)
            Da = @($g | Where-Object { $_.Da }).Count; Weg = @($g | Where-Object { -not $_.Da }).Count; Geraete = $g
            Familie = (Treiber-Familie $p); IstDrucker = $drucker; IstAusnahme = $ausnahme; IstNeueste = $false
            Stufe = ''; Grund = ''
        }
    })
    # Je Familie mit Gerätezuordnung bleibt die neueste Version (z. B. ein vorinstalliertes Update), der benutzte Build sowieso.
    foreach ($f in @($liste | Group-Object Familie | Where-Object Count -gt 1)) {
        if (-not ($f.Group | Where-Object { ($_.Da + $_.Weg) -gt 0 })) { continue }
        $neu = $f.Group | Sort-Object @{ Expression = { ZuVersion $_.Version }; Descending = $true }, @{ Expression = { $_.DatumWert }; Descending = $true } | Select-Object -First 1
        $neu.IstNeueste = $true
    }
    foreach ($x in $liste) {
        if ($x.Da -gt 0)                      { $x.Stufe = 'Nie'; $x.Grund = 'Benutzt' }
        elseif ($x.Klasse -eq 'Extension')    { $x.Stufe = 'Nie'; $x.Grund = 'Extension' }
        elseif ($x.Anbieter -match '^Microsoft') { $x.Stufe = 'Nie'; $x.Grund = 'Microsoft' }
        elseif ($x.IstDrucker)                { $x.Stufe = 'Nie'; $x.Grund = 'Drucker' }
        elseif ($x.IstAusnahme)               { $x.Stufe = 'Nie'; $x.Grund = 'Ausnahme' }
        elseif ($x.IstNeueste)                { $x.Stufe = 'Nie'; $x.Grund = 'Neueste' }
        elseif ($x.Weg -gt 0)                 { $x.Stufe = 'Frage'; $x.Grund = 'NurAlteGeraete' }
        else                                  { $x.Stufe = 'Auto'; $x.Grund = 'OhneGeraet' }
    }
    return $liste
}

function Treiber-Grundtext($grund) {
    switch ($grund) {
        'Benutzt'        { return (T 'von angeschlossenem Gerät benutzt') }
        'Extension'      { return (T 'Erweiterung (Extension), nur melden') }
        'Microsoft'      { return (T 'Microsoft-Paket') }
        'Drucker'        { return (T 'Drucker/Scanner') }
        'Ausnahme'       { return (T 'Ausnahmeliste') }
        'Neueste'        { return (T 'neueste Version der Familie') }
        'NurAlteGeraete' { return (T 'nur nicht angeschlossene Geräte (Rückfrage)') }
        'OhneGeraet'     { return (T 'ohne Gerät (wird entfernt)') }
        default          { return "$grund" }
    }
}

function Treiber-Spalten {
    return @(
        @{ n = (T 'Paket'); e = { $_.Paket } }, @{ n = (T 'Original'); e = { $_.Original } }, @{ n = (T 'Anbieter'); e = { $_.Anbieter } },
        @{ n = (T 'Klasse'); e = { $_.Klasse } }, 'Version', @{ n = (T 'Datum'); e = { $_.Datum } },
        @{ n = (T 'Geräte da/weg'); e = { '{0}/{1}' -f $_.Da, $_.Weg } }, @{ n = (T 'Bewertung'); e = { Treiber-Grundtext $_.Grund } })
}

# Pflicht vor jedem Löschen: aktuelle, gültige Sicherung (sonst Abbruch per Fehler, dann wird nichts gelöscht).
function Sichere-TreiberPflicht {
    Modul-TreiberBackup
    $letzte = Get-ChildItem $backupOrdner -Filter 'Treiber_*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending |
              Where-Object { Ist-GueltigeSicherung $_ } | Select-Object -First 1
    if (-not $letzte) { throw (T 'Keine gültige Treiber-Sicherung gefunden, es wird nichts gelöscht.') }
    Info ((T 'Sicherung: {0}') -f $letzte.FullName)
}

function Entferne-Treiberpakete($liste, [switch]$Deinstallieren) {
    $anz = 0
    foreach ($x in @($liste)) {
        # Ohne /uninstall lehnt Windows Pakete ab, die noch gebraucht werden. /force wird bewusst nicht benutzt.
        if ($Deinstallieren) { & pnputil.exe /delete-driver $x.Paket /uninstall *> $null } else { & pnputil.exe /delete-driver $x.Paket *> $null }
        $code = $LASTEXITCODE
        $weg = $code -eq 0 -or $code -eq 3010
        if (-not $weg) {
            # pnputil-Texte sind übersetzt: statt sie auszuwerten nachsehen, ob das Paket noch da ist (z. B. schon entfernt)
            $noch = @(Get-WindowsDriver -Online -ErrorAction SilentlyContinue | Where-Object { "$($_.Driver)" -ieq $x.Paket -and (Split-Path "$($_.OriginalFileName)" -Leaf) -ieq $x.Original })
            $weg = $noch.Count -eq 0
        }
        if ($code -eq 3010) { $script:NeustartEmpfohlen = $true }
        if ($weg) { Gut ((T '{0} entfernt ({1}, {2}, {3}).') -f $x.Paket, $x.Original, $x.Anbieter, $x.Version); $script:Zaehler.Entfernt++; $anz++ }
        else { Info ((T '{0} bleibt erhalten (noch in Benutzung oder nicht löschbar, Code {1}).') -f $x.Paket, $code); $script:Zaehler.Behalten++ }
    }
    return $anz
}

function Pruefe-Wiederkehrer($inv) {
    $frueher = @($script:Cfg.EntfernteProblemgeraete | Where-Object { $_ })
    if ($frueher.Count -eq 0) { return }
    foreach ($g in @($inv.Geraete | Where-Object { $_.Da -and $_.Name -and ($frueher -contains $_.Name) })) {
        Hinweis ((T '"{0}" wurde früher entfernt und ist wieder da. Meist installiert eine Hersteller-App es neu (z. B. Armoury Crate oder die Audio-Software der Hauptplatine). Dauerhaft: Einstellungen > Apps > Installierte Apps, diese App deinstallieren, statt das Gerät immer wieder zu löschen.') -f $g.Name)
    }
}

function Geister-Kandidaten($inv) {
    $klassen = 'HIDClass', 'USB', 'Monitor', 'Keyboard', 'Mouse', 'WPD', 'Modem', 'XnaComposite', 'AudioEndpoint'
    $druckerUsb = 'VID_(04A9|03F0|04B8|04F9|043D|05CA)'   # typische Drucker-Hersteller-IDs bleiben immer erhalten
    $windows = 'WAN Miniport|MIDI|Volume ?Snapshot|Volume ?Shadow|RRAS|Remote Access|Microsoft'
    $ausIds = @($script:Cfg.TreiberAusnahmeIds | Where-Object { $_ })
    return @($inv.Geraete | Where-Object {
        -not $_.Da -and $_.Klasse -in $klassen -and $_.Id -notmatch '^(ROOT|HTREE)\\' -and
        $_.Id -notmatch $druckerUsb -and $_.Name -notmatch $windows -and -not (Passt-Teil $_.Id $ausIds)
    } | Sort-Object Klasse, Name)
}

function Entferne-Geister($liste) {
    $csv = Join-Path $logOrdner ('Geister_{0:yyyy-MM-dd_HH-mm}.csv' -f (Get-Date))
    $liste | Select-Object Klasse, Name, Status, Id | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Info ((T 'Liste vorher gesichert: {0}') -f $csv)
    foreach ($d in $liste) {
        & pnputil.exe /remove-device $d.Id *> $null
        if ($LASTEXITCODE -eq 0 -or $LASTEXITCODE -eq 3010) { $script:Zaehler.Geister++ }
    }
    Gut ((T '{0} Geister-Einträge entfernt. Windows legt sie beim Anstecken neu an.') -f $script:Zaehler.Geister)
}

function Modul-Treiber {
    Unter (T 'Treiberbestand analysieren')
    $inv = Hole-TreiberInventur
    $bew = @(Bewerte-Treiberpakete $inv)
    $vorher = $bew.Count
    Info ((T '{0} Treiberpakete von Drittanbietern: {1} von angeschlossenen Geräten benutzt, {2} nur von nicht angeschlossenen, {3} ohne jedes Gerät.') -f
          $vorher, @($bew | Where-Object { $_.Da -gt 0 }).Count, @($bew | Where-Object { $_.Da -eq 0 -and $_.Weg -gt 0 }).Count, @($bew | Where-Object { ($_.Da + $_.Weg) -eq 0 }).Count)
    $auto = @($bew | Where-Object Stufe -eq 'Auto')
    $frage = @($bew | Where-Object Stufe -eq 'Frage')
    $ext = @($bew | Where-Object Grund -eq 'Extension')
    $script:Zaehler.InBenutzung += @($bew | Where-Object Grund -eq 'Benutzt').Count
    $script:Zaehler.Geschuetzt += @($bew | Where-Object { $_.Stufe -eq 'Nie' -and $_.Grund -ne 'Benutzt' }).Count
    if ($ext.Count -gt 0) {
        Info ((T '{0} Erweiterungs-Pakete (Klasse Extension): Windows ordnet sie keinem Gerät zu, sie sind aber oft an vorhandenen Geräten aktiv. Sie werden nur gemeldet, nie gelöscht: {1}') -f
              $ext.Count, (($ext | ForEach-Object { '{0} ({1})' -f $_.Paket, $_.Anbieter }) -join ', '))
    }
    $kandidaten = @($auto + $frage)
    if ($kandidaten.Count -eq 0) { Gut (T 'Keine Pakete ohne Gerät oder nur für nicht angeschlossene Geräte, die entfernt werden dürfen.') }
    else {
        Info ((T 'Entfernbar: {0} ohne jedes Gerät, {1} nur nach Rückfrage (Geräte zurzeit nicht angeschlossen):') -f $auto.Count, $frage.Count)
        Tabelle ($kandidaten | Sort-Object Stufe, Anbieter, Original) (Treiber-Spalten)
    }
    $ausgenommen = @($bew | Where-Object { $_.Grund -eq 'Ausnahme' })
    if ($ausgenommen.Count -gt 0) { Info ((T '{0} Pakete stehen auf der Ausnahmeliste (Einstellungen [E], Punkt 6).') -f $ausgenommen.Count) }

    Unter (T 'Benutzte Treiber, die älter als 3 Jahre sind')
    $datumFormat = T 'dd.MM.yyyy'
    $grenze = (Get-Date).AddYears(-3)
    $geraeteCim = @()
    try { $geraeteCim = @(Get-CimInstance Win32_PnPSignedDriver -ErrorAction Stop | Where-Object { "$($_.InfName)" -match '^oem\d+\.inf$' }) } catch { }
    $alt = @($geraeteCim | Where-Object { $_.DeviceName -and (Treiber-Datum $_.DriverDate) -and (Treiber-Datum $_.DriverDate) -lt $grenze } |
             Sort-Object { Treiber-Datum $_.DriverDate } | Select-Object -First 15)
    if ($alt.Count -eq 0) { Gut (T 'Keine. Alle benutzten Drittanbieter-Treiber sind jünger als 3 Jahre.') }
    else {
        Info ((T '{0} Geräte nutzen einen Treiber älter als 3 Jahre (das ist oft in Ordnung, z. B. bei Chipsatz-Treibern):') -f $alt.Count)
        Tabelle $alt @(
            @{ n = (T 'Gerät'); e = { $_.DeviceName } }, @{ n = (T 'Anbieter'); e = { $_.DriverProviderName } },
            @{ n = 'Version'; e = { $_.DriverVersion } }, @{ n = (T 'Datum'); e = { $x = Treiber-Datum $_.DriverDate; if ($x) { $x.ToString($datumFormat) } } }, @{ n = (T 'Paket'); e = { $_.InfName } })
        Info (T 'Neuere Versionen: Modul "Treiber-Updates" prüft Windows Update; sonst auf der Seite des Geräte-Herstellers nachsehen.')
        Info (T 'Das Datum dient nur zur Info, gelöscht wird nie nach Alter.')
    }

    Unter (T 'Geräte mit Problemen')
    $problem = @($inv.Geraete | Where-Object { $_.Da -and $_.Status -ne 'OK' })
    if ($problem.Count -gt 0) {
        Hinweis ((T '{0} angeschlossene Geräte melden ein Problem:') -f $problem.Count)
        Tabelle $problem @('Klasse', 'Name', 'Status', @{ n = (T 'Fehler'); e = { Geraete-Fehlertext $_.Code } }, @{ n = (T 'Paket'); e = { $_.Paket } })
        Info (T 'Entfernen samt Treiberpaket: Modul "Problemgeräte" (nur im Menü).')
    } else { Gut (T 'Keine Geräte mit Problemen.') }
    Pruefe-Wiederkehrer $inv

    Unter (T 'Alte Treiberpakete entfernen')
    if ($kandidaten.Count -eq 0) { Info (T 'Nichts zu entfernen.') }
    elseif ($NurAnzeigen) { Info ((T 'Nur anzeigen: {0} würden entfernt, {1} nur nach Rückfrage.') -f $auto.Count, $frage.Count) }
    else {
        $wahl = @()
        if ($auto.Count -gt 0) {
            if ($Unbeaufsichtigt) { $wahl += $auto }
            elseif (JaNein ((T '{0} Pakete ohne jedes Gerät entfernen (vorher wird gesichert)?') -f $auto.Count)) { $wahl += $auto }
        }
        if ($frage.Count -gt 0) {
            if ($Unbeaufsichtigt) { Info ((T '{0} Pakete für nicht angeschlossene Geräte bleiben (nur mit Rückfrage im Menü).') -f $frage.Count) }
            else {
                Write-Host (T 'Pakete, deren Geräte zurzeit nicht angeschlossen sind (z. B. Handy, Drucker, USB-Stick):')
                $n = 0
                foreach ($x in $frage) { $n++; Write-Host ('  [{0}] {1}  {2}  {3}  {4}  ({5})' -f $n, $x.Paket, $x.Original, $x.Anbieter, $x.Version, ((@($x.Geraete | ForEach-Object Name | Where-Object { $_ } | Select-Object -Unique -First 2)) -join ', ')) }
                $nummern = Lese-Nummern (Read-Host (T 'Welche entfernen? Nummern (z. B. 1,3-5), A = alle, Enter = keine')) $frage.Count
                foreach ($i in $nummern) { $wahl += $frage[$i - 1] }
            }
        }
        if ($wahl.Count -eq 0) { Info (T 'Nichts ausgewählt, nichts entfernt.') }
        else {
            Sichere-TreiberPflicht   # schlägt die Sicherung fehl, endet das Modul hier und es wird nichts gelöscht
            $anz = Entferne-Treiberpakete $wahl
            $nachher = @(Get-WindowsDriver -Online -ErrorAction SilentlyContinue).Count
            Info ((T 'Treiberpakete vorher {0}, nachher {1} ({2} entfernt).') -f $vorher, $nachher, $anz)
            if ($anz -gt 0) {
                $script:NeustartEmpfohlen = $true
                Info (T 'Nach dem Neustart Ton, Maus, Tastatur und andere Geräte kurz testen. Rückgängig: Sicherung entpacken, dann pnputil /add-driver "<Ordner>\*.inf" /subdirs /install')
            }
        }
    }

    Unter (T 'Nicht angeschlossene Geräte-Einträge (Geister)')
    $geister = @(Geister-Kandidaten $inv)
    if ($geister.Count -eq 0) { Gut (T 'Keine entfernbaren Geister-Einträge.') }
    else {
        Info ((T '{0} Einträge nicht angeschlossener Geräte (USB, HID, Monitor, Audio-Endpunkte u. a.; Windows-eigene Einträge, Drucker und Ausnahmen bleiben außen vor).') -f $geister.Count)
        if ($NurAnzeigen) { Tabelle ($geister | Select-Object -First 30) @('Klasse', 'Name', 'Id') }
        elseif ($GeisterEntfernen -or (-not $Unbeaufsichtigt -and (JaNein (T 'Diese Einträge entfernen (Liste wird vorher als CSV gesichert)?')))) { Entferne-Geister $geister }
        else { Info (T 'Nicht entfernt. Entfernen: hier mit j bestätigen oder Parameter -GeisterEntfernen.') }
    }
}

function Modul-TreiberInventur {
    $inv = Hole-TreiberInventur
    $bew = @(Bewerte-Treiberpakete $inv)
    $abschnitte = @(
        @{ Titel = (T '1. Geister: nicht angeschlossene Geräte'); Daten = @($inv.Geraete | Where-Object { -not $_.Da } | Sort-Object Klasse, Name); Spalten = @('Klasse', 'Name', 'Paket', 'Id') },
        @{ Titel = (T '2. Angeschlossene Geräte mit Fehler oder deaktiviert'); Daten = @($inv.Geraete | Where-Object { $_.Da -and $_.Status -ne 'OK' } | Sort-Object Klasse, Name); Spalten = @('Klasse', 'Name', 'Status', @{ n = (T 'Fehler'); e = { Geraete-Fehlertext $_.Code } }, 'Paket', 'Id') },
        @{ Titel = (T '3. Pakete ohne Gerät (0/0)'); Daten = @($bew | Where-Object { ($_.Da + $_.Weg) -eq 0 } | Sort-Object Anbieter, Original); Spalten = (Treiber-Spalten) },
        @{ Titel = (T '4. Pakete nur mit nicht angeschlossenen Geräten'); Daten = @($bew | Where-Object { $_.Da -eq 0 -and $_.Weg -gt 0 } | Sort-Object Anbieter, Original); Spalten = (Treiber-Spalten) },
        @{ Titel = (T '5. Pakete in Benutzung'); Daten = @($bew | Where-Object { $_.Da -gt 0 } | Sort-Object Anbieter, Original); Spalten = (Treiber-Spalten) }
    )
    $text = New-Object System.Text.StringBuilder
    [void]$text.AppendLine(((T 'Treiber-Inventur {0}, {1}') -f $env:COMPUTERNAME, (Get-Date).ToString('yyyy-MM-dd HH:mm')))
    [void]$text.AppendLine(((T 'Geräte: {0}, davon nicht angeschlossen: {1}. Treiberpakete von Drittanbietern: {2}.') -f $inv.Geraete.Count, @($inv.Geraete | Where-Object { -not $_.Da }).Count, $bew.Count))
    [void]$text.AppendLine(((T 'Bewertung: {0} ohne Gerät (würden entfernt), {1} nur nach Rückfrage, {2} bleiben.') -f @($bew | Where-Object Stufe -eq 'Auto').Count, @($bew | Where-Object Stufe -eq 'Frage').Count, @($bew | Where-Object Stufe -eq 'Nie').Count))
    foreach ($a in $abschnitte) {
        Info ('{0}: {1}' -f $a.Titel, $a.Daten.Count)
        [void]$text.AppendLine('')
        [void]$text.AppendLine(('== {0} ({1}) ==' -f $a.Titel, $a.Daten.Count))
        if ($a.Daten.Count -gt 0) { [void]$text.AppendLine(($a.Daten | Format-Table $a.Spalten -AutoSize | Out-String -Width 400).TrimEnd()) }
    }
    if (-not (Test-Path -LiteralPath $logOrdner)) { New-Item -ItemType Directory -Path $logOrdner -Force | Out-Null }
    $basis = Join-Path $logOrdner ('Treiber-Inventur_{0:yyyy-MM-dd_HH-mm}' -f (Get-Date))
    Set-Content -LiteralPath "$basis.txt" -Value $text.ToString() -Encoding UTF8 -ErrorAction Stop
    $bew | Select-Object Paket, Original, Anbieter, Klasse, Version, Datum, Da, Weg, Stufe, @{ n = 'Bewertung'; e = { Treiber-Grundtext $_.Grund } } |
        Export-Csv -LiteralPath "$basis.csv" -NoTypeInformation -Encoding UTF8 -Delimiter ((Get-Culture).TextInfo.ListSeparator) -ErrorAction Stop
    Gut ((T 'Bericht: {0}.txt (Pakete zusätzlich als CSV für Excel)') -f $basis)
    Pruefe-Wiederkehrer $inv
}

function Modul-Problemgeraete {
    $inv = Hole-TreiberInventur
    $bew = @(Bewerte-Treiberpakete $inv)
    Pruefe-Wiederkehrer $inv
    $liste = @($inv.Geraete | Where-Object { $_.Da -and $_.Status -ne 'OK' } | Sort-Object Klasse, Name)
    if ($liste.Count -eq 0) { Gut (T 'Keine angeschlossenen Geräte mit Problemen.'); return }
    $n = 0
    $zeilen = foreach ($g in $liste) { $n++; [pscustomobject]@{ Nr = $n; Klasse = $g.Klasse; Name = $g.Name; Fehler = (Geraete-Fehlertext $g.Code); Paket = $g.Paket } }
    Tabelle @($zeilen) @('Nr', @{ n = (T 'Klasse'); e = { $_.Klasse } }, 'Name', @{ n = (T 'Fehler'); e = { $_.Fehler } }, @{ n = (T 'Paket'); e = { $_.Paket } })
    Info (T 'Bei "kein Treiber (Code 28)" hilft Entfernen nicht, dann besser Modul "Treiber-Updates" oder die Seite des Herstellers.')
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    $nummern = Lese-Nummern (Read-Host (T 'Welche Geräte samt Treiberpaket entfernen? Nummern (z. B. 1,3), Enter = keine')) $liste.Count
    if ($nummern.Count -eq 0) { Info (T 'Nichts ausgewählt.'); return }
    $wahl = @(foreach ($i in $nummern) { $liste[$i - 1] })
    foreach ($g in $wahl) { Info ('{0} ({1}) - {2}' -f $g.Name, $g.Klasse, $g.Id) }
    if (-not (JaNein ((T '{0} Gerät(e) entfernen? Vorher wird gesichert.') -f $wahl.Count))) { Info (T 'Abgebrochen, nichts geändert.'); return }
    Sichere-TreiberPflicht
    $namen = @($script:Cfg.EntfernteProblemgeraete | Where-Object { $_ })
    foreach ($g in $wahl) {
        & pnputil.exe /remove-device $g.Id *> $null
        $code = $LASTEXITCODE
        if ($code -eq 0 -or $code -eq 3010) { Gut ((T 'Gerät entfernt: {0}') -f $g.Name) }
        else { Hinweis ((T 'Gerät nicht entfernt (Code {0}): {1}') -f $code, $g.Name); continue }
        if ($g.Name) { $namen = @(@($namen) + $g.Name | Select-Object -Unique | Select-Object -Last 20) }
        if ($g.Paket -notmatch '^oem\d+\.inf$') { continue }   # Windows-eigener Treiber: Paket bleibt
        $pk = $bew | Where-Object { $_.Paket -eq $g.Paket } | Select-Object -First 1
        $andere = @($inv.Geraete | Where-Object { $_.Paket -eq $g.Paket -and $_.Da -and $_.Id -ne $g.Id })
        if (-not $pk) { continue }
        if ($andere.Count -gt 0) { Info ((T 'Paket {0} bleibt: noch von {1} benutzt.') -f $g.Paket, (($andere | Select-Object -First 2 | ForEach-Object Name) -join ', ')); continue }
        if ($pk.Klasse -eq 'Extension' -or $pk.Anbieter -match '^Microsoft' -or $pk.IstDrucker -or $pk.IstAusnahme) { Info ((T 'Paket {0} bleibt (geschützt).') -f $g.Paket); continue }
        [void](Entferne-Treiberpakete @($pk) -Deinstallieren)
    }
    $script:Cfg.EntfernteProblemgeraete = $namen
    [void](Speichere-Cfg)
    $script:NeustartEmpfohlen = $true
    Info (T 'Taucht ein entferntes Gerät nach dem Neustart wieder auf, installiert es meist eine Hersteller-App neu. Dann die App unter Einstellungen > Apps > Installierte Apps deinstallieren.')
}

function Installiere-Updates($typ, $name, $spalten) {
    Initialize-WUModul
    $u = @(Get-WindowsUpdate -MicrosoftUpdate -UpdateType $typ -ErrorAction Stop)
    if ($u.Count -eq 0) { Gut ((T 'Keine {0} verfügbar.') -f $name); return }
    Hinweis ((T '{0} {1} verfügbar:') -f $u.Count, $name)
    Tabelle $u $spalten
    if (-not $NurAnzeigen) { Install-WindowsUpdate -MicrosoftUpdate -UpdateType $typ -AcceptAll -IgnoreReboot }
}
function Modul-TreiberUpdate {
    # Zeigt zu jedem angebotenen Treiber-Update, welche Version gerade installiert ist und welche neu kommt.
    # Die Treiber-Felder (DriverModel, DriverHardwareID, DriverVerDate) liefert Windows Update nur für Treiber;
    # fehlen sie, bleibt die Spalte leer bzw. "?".
    Initialize-WUModul
    $name = T 'Treiber-Updates'
    $u = @(Get-WindowsUpdate -MicrosoftUpdate -UpdateType Driver -ErrorAction Stop)
    if ($u.Count -eq 0) { Gut ((T 'Keine {0} verfügbar.') -f $name); return }
    Hinweis ((T '{0} {1} verfügbar:') -f $u.Count, $name)
    $inst = @()
    try { $inst = @(Get-CimInstance Win32_PnPSignedDriver -ErrorAction Stop | Where-Object HardWareID) } catch { }
    $datumFormat = T 'dd.MM.yyyy'
    $zeilen = foreach ($x in $u) {
        $neuVer = if ("$($x.Title)" -match '(\d+(\.\d+){1,3})\s*$') { $Matches[1] } else { '' }
        $neuDat = ''
        $nd = Treiber-Datum $x.DriverVerDate
        if ($nd) { $neuDat = $nd.ToString($datumFormat) }
        $hw = "$($x.DriverHardwareID)"
        $jetzt = if ($hw) { $inst | Where-Object { "$($_.HardWareID)".StartsWith($hw, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1 }
        [pscustomobject]@{
            Geraet    = $(if ($x.DriverModel) { "$($x.DriverModel)" } else { "$($x.Title)" })
            Anbieter  = "$($x.DriverProvider)"
            Jetzt     = $(if ($jetzt) { $jd = Treiber-Datum $jetzt.DriverDate; '{0} ({1})' -f $jetzt.DriverVersion, $(if ($jd) { $jd.ToString($datumFormat) } else { '?' }) } else { '?' })
            Neu       = ('{0} ({1})' -f $(if ($neuVer) { $neuVer } else { '?' }), $(if ($neuDat) { $neuDat } else { '?' })).Trim()
            Groesse   = $x.Size
        }
    }
    Tabelle @($zeilen) @(
        @{ n = (T 'Gerät'); e = { $_.Geraet } }, @{ n = (T 'Anbieter'); e = { $_.Anbieter } },
        @{ n = (T 'Installiert'); e = { $_.Jetzt } }, @{ n = (T 'Neu'); e = { $_.Neu } }, @{ n = (T 'Größe'); e = { $_.Groesse } })
    Info (T '"?" = nicht eindeutig zuzuordnen; Windows wählt beim Installieren selbst das passende Gerät.')
    if (-not $NurAnzeigen) {
        Install-WindowsUpdate -MicrosoftUpdate -UpdateType Driver -AcceptAll -IgnoreReboot
        Info (T 'Die alten Versionen räumt das Modul "Treiber aufräumen" beim nächsten Lauf weg (nach Sicherung).')
    }
}
function Modul-WinUpdate     { Installiere-Updates 'Software' (T 'Windows-Updates') @('KB', 'Title', 'Size') }

function Modul-Winget {
    if (Get-Command winget.exe -ErrorAction SilentlyContinue) {
        & winget.exe source update *> $null
        & winget.exe upgrade --include-unknown --accept-source-agreements
        if (-not $NurAnzeigen) {
            & winget.exe upgrade --all --include-unknown --silent --accept-package-agreements --accept-source-agreements
            Info (T 'Store-Apps ...')
            & winget.exe upgrade --all --source msstore --silent --accept-package-agreements --accept-source-agreements
        }
    } else { Hinweis (T 'winget wurde nicht gefunden. Im Microsoft Store "App-Installer" installieren/aktualisieren.') }

    # Chocolatey und Scoop nur, wenn sie installiert sind
    if (Get-Command choco.exe -ErrorAction SilentlyContinue) {
        Unter 'Chocolatey'
        & choco.exe outdated
        if (-not $NurAnzeigen) {
            & choco.exe upgrade all -y --no-progress
            if ($LASTEXITCODE -in 1641, 3010) { $script:NeustartEmpfohlen = $true }
            elseif ($LASTEXITCODE -ne 0) { Hinweis ((T 'Chocolatey meldet Code {0}.') -f $LASTEXITCODE) }
        }
    }
    $scoop = Get-Command scoop -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($scoop) {
        Unter 'Scoop'
        & $scoop.Source update
        & $scoop.Source status
        if (-not $NurAnzeigen) { & $scoop.Source update '*' }
    }
}

function Modul-Office {
    $c2r = Join-Path $env:CommonProgramFiles 'Microsoft Shared\ClickToRun\OfficeC2RClient.exe'
    if (-not (Test-Path $c2r)) { Info (T 'Keine Click-to-Run-Office-Installation gefunden.'); return }
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    Start-Process -FilePath $c2r -ArgumentList '/update user displaylevel=false' -Wait
    Gut (T 'Office-Update angestoßen (läuft ggf. im Hintergrund weiter).')
}

function Modul-Defender {
    try {
        $s = Get-MpComputerStatus -ErrorAction Stop
        Info ((T 'Signaturen: {0} vom {1:dd.MM.yyyy}') -f $s.AntivirusSignatureVersion, $s.AntivirusSignatureLastUpdated)
        if ($s.RealTimeProtectionEnabled) { Gut (T 'Echtzeitschutz ist aktiv.') } else { Hinweis (T 'Echtzeitschutz ist AUS.') }
        $funde = @(Get-MpThreatDetection -ErrorAction SilentlyContinue | Where-Object { $_.InitialDetectionTime -gt (Get-Date).AddDays(-30) })
        if ($funde.Count -gt 0) { Hinweis ((T '{0} Bedrohungs-Erkennung(en) in den letzten 30 Tagen (Windows-Sicherheit prüfen).') -f $funde.Count) }
        else { Gut (T 'Keine Erkennungen in den letzten 30 Tagen.') }
        if ($NurAnzeigen) { return }
        Update-MpSignature -ErrorAction Stop
        Gut (T 'Signaturen aktualisiert.')
        Info (T 'Schnellscan läuft ...')
        Start-MpScan -ScanType QuickScan -ErrorAction Stop
        Gut (T 'Schnellscan abgeschlossen.')
    } catch { Hinweis ((T 'Defender nicht verfügbar (evtl. anderer Virenscanner aktiv): {0}') -f $_.Exception.Message) }
}

function Modul-Aufraeumen {
    $lw = $env:SystemDrive.TrimEnd(':')
    $frei0 = (Get-PSDrive -Name $lw).Free
    $grenze = (Get-Date).AddDays(-3)
    $summe = 0; $anzahl = 0
    foreach ($ordner in (@($env:TEMP, (Join-Path $env:WINDIR 'Temp')) | Select-Object -Unique)) {
        $wurzel = [IO.Path]::GetPathRoot($ordner)
        if ($wurzel -and (Ist-Ausgeschlossen $wurzel.Substring(0, 1))) { Info ((T '{0} liegt auf einem ausgenommenen Laufwerk, übersprungen.') -f $ordner); continue }
        $dateien = @(Get-ChildItem -LiteralPath $ordner -Recurse -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $grenze })
        $summe += ($dateien | Measure-Object Length -Sum).Sum
        $anzahl += $dateien.Count
        if (-not $NurAnzeigen) { $dateien | Remove-Item -Force -ErrorAction SilentlyContinue }
    }
    $mb = [math]::Round($summe / 1MB, 1)
    if ($NurAnzeigen) { Info ((T '{0} Temp-Dateien (älter als 3 Tage) = {1} MB würden gelöscht.') -f $anzahl, $mb); return }
    Gut ((T 'Temp-Dateien (älter als 3 Tage) bereinigt: {0} Dateien, ca. {1} MB. Dateien in Benutzung bleiben.') -f $anzahl, $mb)

    Unter (T 'Komponentenspeicher aufräumen (DISM)')
    if (Ist-Ausgeschlossen $lw) { Info ((T 'Systemlaufwerk {0}: ist ausgenommen, übersprungen.') -f $lw) }
    else { & dism.exe /Online /Cleanup-Image /StartComponentCleanup }

    # Papierkorb je Laufwerk leeren, damit ausgenommene Laufwerke unberührt bleiben
    $ziele = @(Get-Volume -ErrorAction SilentlyContinue |
               Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' -and -not (Ist-Ausgeschlossen $_.DriveLetter) } |
               ForEach-Object { "$($_.DriveLetter)" })
    if ($ziele.Count -gt 0 -and (JaNein ((T 'Papierkorb leeren auf {0}? (Inhalt ist danach weg)') -f (($ziele | ForEach-Object { "${_}:" }) -join ', ')))) {
        foreach ($d in $ziele) {
            try { Clear-RecycleBin -DriveLetter $d -Force -ErrorAction Stop; Gut ((T 'Papierkorb auf {0}: geleert.') -f $d) }
            catch { Info ((T 'Papierkorb auf {0}: nicht geleert (evtl. schon leer).') -f $d) }
        }
    }
    Gut ((T 'Freier Platz auf {0}: insgesamt {1} MB mehr.') -f $lw, [math]::Round(((Get-PSDrive -Name $lw).Free - $frei0) / 1MB, 1))
}

function Modul-Integritaet {
    if ($NurAnzeigen) {
        & dism.exe /Online /Cleanup-Image /CheckHealth
        Info (T 'Vollständige Reparatur (DISM RestoreHealth + SFC) übersprungen (Nur anzeigen).')
        return
    }
    Unter (T 'DISM: Windows-Abbild reparieren')
    & dism.exe /Online /Cleanup-Image /RestoreHealth
    if ($LASTEXITCODE -eq 0) { Gut (T 'DISM abgeschlossen.') } else { Hinweis ((T 'DISM meldet Code {0}.') -f $LASTEXITCODE) }
    Unter (T 'SFC: Systemdateien prüfen')
    & sfc.exe /scannow
    Info (T 'Details bei Bedarf: %windir%\Logs\CBS\CBS.log')
}

function Modul-Laufwerke {
    Unter (T 'Datenträger-Gesundheit')
    Sicher (T 'Datenträger') {
        $platten = Get-PhysicalDisk -ErrorAction Stop
        Tabelle $platten @('FriendlyName', 'MediaType', 'BusType', @{ n = 'GB'; e = { [math]::Round($_.Size / 1GB) } }, 'HealthStatus', 'OperationalStatus')
        foreach ($p in $platten) {
            $z = $p | Get-StorageReliabilityCounter -ErrorAction SilentlyContinue
            if ($z) { Info ((T '{0}: {1} °C, Verschleiß {2}, Betriebsstunden {3}, Lesefehler {4}') -f $p.FriendlyName, $z.Temperature, $z.Wear, $z.PowerOnHours, $z.ReadErrorsTotal) }
            if ($p.HealthStatus -ne 'Healthy') { Hinweis ((T '{0}: Zustand = {1}. Backup machen!') -f $p.FriendlyName, $p.HealthStatus) }
        }
    }

    Unter (T 'Belegung')
    $volumes = @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' })
    $txtAus = T 'ausgenommen'; $txtJa = T 'ja'
    Tabelle $volumes @('DriveLetter', 'FileSystemLabel', 'FileSystem',
        @{ n = (T 'Gesamt GB'); e = { [math]::Round($_.Size / 1GB, 1) } },
        @{ n = (T 'Frei GB');   e = { [math]::Round($_.SizeRemaining / 1GB, 1) } },
        @{ n = (T 'Frei %');    e = { if ($_.Size) { [math]::Round(100 * $_.SizeRemaining / $_.Size) } } },
        @{ n = (T 'Wartung?');  e = { if (Ist-Ausgeschlossen $_.DriveLetter) { $txtAus } else { $txtJa } } },
        'HealthStatus')
    foreach ($v in $volumes) {
        if ($v.Size -and (100 * $v.SizeRemaining / $v.Size) -lt 10) { Hinweis ((T 'Laufwerk {0}: hat weniger als 10 % frei.') -f $v.DriveLetter) }
    }

    $ntfs = @($volumes | Where-Object { $_.FileSystem -eq 'NTFS' -and -not (Ist-Ausgeschlossen $_.DriveLetter) })
    $uebersprungen = @($volumes | Where-Object { Ist-Ausgeschlossen $_.DriveLetter } | ForEach-Object { "$($_.DriveLetter):" })
    if ($uebersprungen.Count -gt 0) { Info ((T 'Von chkdsk, TRIM und Defrag ausgenommen: {0}') -f ($uebersprungen -join ', ')) }

    Unter (T 'Dateisystem prüfen (chkdsk /scan, nur lesen)')
    foreach ($v in $ntfs) {
        Info "chkdsk $($v.DriveLetter): ..."
        & chkdsk.exe "$($v.DriveLetter):" /scan
        if ($LASTEXITCODE -ge 3) { Hinweis ((T 'chkdsk meldet für {0}: Code {1}. Dateisystem reparieren lassen: chkdsk {0}: /f (ggf. beim nächsten Neustart).') -f $v.DriveLetter, $LASTEXITCODE) }
    }

    Unter (T 'Optimieren (SSD: TRIM, HDD: Defrag)')
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).') }
    else { foreach ($v in $ntfs) { Info "defrag $($v.DriveLetter): ..."; & defrag.exe "$($v.DriveLetter):" /O } }
}

function Modul-Netzwerk {
    Tabelle @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' }) @('Name', 'InterfaceDescription', 'LinkSpeed')
    if (Test-Connection -ComputerName 1.1.1.1 -Count 2 -Quiet -ErrorAction SilentlyContinue) { Gut (T 'Internet erreichbar (1.1.1.1).') } else { Hinweis (T 'Keine Verbindung zu 1.1.1.1.') }
    try { Resolve-DnsName microsoft.com -ErrorAction Stop | Out-Null; Gut (T 'DNS-Auflösung funktioniert.') } catch { Hinweis (T 'DNS-Auflösung fehlgeschlagen.') }
    if ($NurAnzeigen) { return }
    & ipconfig.exe /flushdns | Out-Null
    Gut (T 'DNS-Cache geleert.')
    if (JaNein (T 'Winsock und TCP/IP komplett zurücksetzen? (Neustart nötig)')) {
        & netsh.exe winsock reset | Out-Null
        & netsh.exe int ip reset | Out-Null
        $script:NeustartEmpfohlen = $true
        Gut (T 'Netzwerk-Stack zurückgesetzt, Neustart erforderlich.')
    }
}

function Modul-Bericht {
    $os = Get-CimInstance Win32_OperatingSystem
    $tage = ((Get-Date) - $os.LastBootUpTime).TotalDays
    Info ((T 'Windows:       {0} (Build {1})') -f $os.Caption, $os.BuildNumber)
    Info ((T 'Letzter Start: {0:dd.MM.yyyy HH:mm} ({1:N1} Tage her)') -f $os.LastBootUpTime, $tage)
    if ($tage -gt 7) { Hinweis (T 'Herunterfahren mit Schnellstart ist kein echter Neustart. Für einen frischen Zustand "Neu starten" wählen.') }
    Info ((T 'RAM:           {0:N1} GB frei von {1:N1} GB') -f ($os.FreePhysicalMemory / 1MB), ($os.TotalVisibleMemorySize / 1MB))

    Unter (T 'Autostart-Einträge')
    $autostart = @(Get-CimInstance Win32_StartupCommand -ErrorAction SilentlyContinue)
    Info ((T '{0} Einträge:') -f $autostart.Count)
    Tabelle $autostart @('Name', 'Location', 'Command')

    Unter (T 'Abstürze und unerwartete Neustarts (30 Tage)')
    $k41 = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-Kernel-Power'; Id = 41; StartTime = (Get-Date).AddDays(-30) } -ErrorAction SilentlyContinue)
    if ($k41.Count -gt 0) { Hinweis ((T '{0}x unerwartetes Herunterfahren/Absturz (Kernel-Power 41), zuletzt {1:dd.MM.yyyy HH:mm}.') -f $k41.Count, $k41[0].TimeCreated) }
    else { Gut (T 'Keine unerwarteten Neustarts (Kernel-Power 41).') }
    $dumpOrdner = Join-Path $env:WINDIR 'Minidump'
    if (Test-Path $dumpOrdner) {
        $dumps = @(Get-ChildItem $dumpOrdner -Filter '*.dmp' -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -gt (Get-Date).AddDays(-30) })
        if ($dumps.Count -gt 0) { Hinweis ((T '{0} Minidump(s) der letzten 30 Tage in {1} (Bluescreens).') -f $dumps.Count, $dumpOrdner) }
        else { Gut (T 'Keine Minidumps der letzten 30 Tage.') }
    }

    Unter (T 'Fehlerereignisse (kritisch/Fehler) der letzten 7 Tage')
    $ereignisse = @(Get-WinEvent -FilterHashtable @{ LogName = 'System', 'Application'; Level = 1, 2; StartTime = (Get-Date).AddDays(-7) } -ErrorAction SilentlyContinue)
    if ($ereignisse.Count -eq 0) { Gut (T 'Keine Fehlerereignisse.'); return }
    Info ((T '{0} Ereignisse, häufigste Quellen:') -f $ereignisse.Count)
    Tabelle ($ereignisse | Group-Object ProviderName | Sort-Object Count -Descending | Select-Object -First 8) @('Count', 'Name')
    if ($ereignisse | Where-Object { $_.ProviderName -match 'WHEA' }) { Hinweis (T 'WHEA-Ereignisse = Hardwarefehler (CPU/RAM/PCIe). Bei gebrauchter Hardware ernst nehmen.') }
}

function Modul-Inventar {
    # Reines Auslesen; die Ausgabe landet auch im Protokoll
    $speicherTyp = @{ 20 = 'DDR'; 21 = 'DDR2'; 24 = 'DDR3'; 26 = 'DDR4'; 27 = 'LPDDR'; 28 = 'LPDDR2'; 29 = 'LPDDR3'; 30 = 'LPDDR4'; 34 = 'DDR5'; 35 = 'LPDDR5' }

    Unter (T 'Mainboard und BIOS')
    Sicher (T 'Mainboard/BIOS') {
        $b = Get-CimInstance Win32_BaseBoard -ErrorAction Stop | Select-Object -First 1
        $bios = Get-CimInstance Win32_BIOS -ErrorAction Stop | Select-Object -First 1
        Info ((T 'Mainboard: {0} {1}') -f $b.Manufacturer, $b.Product)
        Info ((T 'BIOS:      {0}, Version {1}, Datum {2:dd.MM.yyyy}') -f $bios.Manufacturer, $bios.SMBIOSBIOSVersion, $bios.ReleaseDate)
    }

    Unter (T 'Prozessor')
    Sicher 'CPU' {
        Tabelle @(Get-CimInstance Win32_Processor -ErrorAction Stop) @(
            @{ n = 'CPU'; e = { ($_.Name -replace '\s+', ' ').Trim() } }, @{ n = (T 'Kerne'); e = { $_.NumberOfCores } },
            @{ n = 'Threads'; e = { $_.NumberOfLogicalProcessors } }, @{ n = 'MHz max'; e = { $_.MaxClockSpeed } }, @{ n = (T 'Sockel'); e = { $_.SocketDesignation } })
    }

    Unter (T 'Arbeitsspeicher (Riegel laut SMBIOS)')
    Sicher 'RAM' {
        $riegel = @(Get-CimInstance Win32_PhysicalMemory -ErrorAction Stop)
        if ($riegel.Count -eq 0) { Info (T 'Keine Riegel-Daten verfügbar.'); return }
        Tabelle $riegel @(
            @{ n = 'Slot'; e = { $_.DeviceLocator } }, @{ n = (T 'Hersteller'); e = { "$($_.Manufacturer)".Trim() } },
            @{ n = (T 'Teilenummer'); e = { "$($_.PartNumber)".Trim() } }, @{ n = 'GB'; e = { [math]::Round($_.Capacity / 1GB) } },
            @{ n = (T 'Typ'); e = { if ($speicherTyp.ContainsKey([int]$_.SMBIOSMemoryType)) { $speicherTyp[[int]$_.SMBIOSMemoryType] } else { "Code $($_.SMBIOSMemoryType)" } } },
            @{ n = (T 'Nenn MHz'); e = { $_.Speed } }, @{ n = (T 'Aktuell MHz'); e = { $_.ConfiguredClockSpeed } })
        Info ((T 'Gesamt: {0} GB in {1} Riegel(n)') -f [math]::Round(($riegel | Measure-Object Capacity -Sum).Sum / 1GB), $riegel.Count)
        if ($riegel | Where-Object { $_.Speed -and $_.ConfiguredClockSpeed -and $_.ConfiguredClockSpeed -lt $_.Speed }) {
            Info (T 'Hinweis: Mindestens ein Riegel läuft langsamer als sein Nenntakt (XMP/EXPO aus oder Board begrenzt).')
        }
    }

    Unter (T 'Grafik')   # VRAM bewusst nicht angezeigt: AdapterRAM ist ein 32-Bit-Wert und für große Karten falsch
    Sicher (T 'Grafikkarte') {
        $datumFormat = T 'dd.MM.yyyy'
        Tabelle @(Get-CimInstance Win32_VideoController -ErrorAction Stop) @('Name', 'DriverVersion', @{ n = (T 'Treiberdatum'); e = { if ($_.DriverDate) { $_.DriverDate.ToString($datumFormat) } } })
    }

    Unter (T 'Datenträger')
    Sicher (T 'Datenträger') {
        Tabelle @(Get-PhysicalDisk -ErrorAction Stop) @('FriendlyName', 'MediaType', 'BusType', @{ n = 'GB'; e = { [math]::Round($_.Size / 1GB) } }, 'HealthStatus')
    }

    Unter (T 'Sicherheit (Windows 11-Voraussetzungen)')
    try { Info ((T 'Secure Boot: {0}') -f $(if (Confirm-SecureBootUEFI -ErrorAction Stop) { T 'an' } else { T 'aus' })) }
    catch { Info (T 'Secure Boot: nicht abfragbar (Legacy-BIOS/CSM oder nicht unterstützt).') }
    try { $t = Get-Tpm -ErrorAction Stop; Info ((T 'TPM: vorhanden = {0}, bereit = {1}') -f $t.TpmPresent, $t.TpmReady) }
    catch { Info (T 'TPM: nicht abfragbar.') }
}

# ---------------------------------------------------------------
# Neue Module (2026-12-17): Sicherheit, WUReparatur, Browser, Supportpaket, GrosseOrdner, Autostart, Akku, Speichertest
# ---------------------------------------------------------------

# Sicherheits-Check: nur lesen. Ampel: Gruen = OK, Gelb = prüfen, Rot = Warnung, Grau = nicht abfragbar.
function Sicherheits-Zeile($bereich, $ampel, $detail) { [pscustomobject]@{ Bereich = $bereich; Ampel = $ampel; Detail = $detail } }
function Ampel-Wort($ampel) { switch ($ampel) { 'Gruen' { T 'OK' } 'Gelb' { T 'prüfen' } 'Rot' { T 'WARNUNG' } default { T 'unbekannt' } } }
function Hole-Sicherheit {
    $z = New-Object System.Collections.Generic.List[object]

    $fw = T 'Firewall'
    try {
        $fwProfile = $null
        try { $fwProfile = @(Get-NetFirewallProfile -PolicyStore ActiveStore -ErrorAction Stop) } catch { $fwProfile = @(Get-NetFirewallProfile -ErrorAction Stop) }
        $aus = @($fwProfile | Where-Object { "$($_.Enabled)" -eq 'False' } | ForEach-Object { $_.Name })
        if ($aus.Count -eq 0) { $z.Add((Sicherheits-Zeile $fw 'Gruen' (T 'alle Profile an'))) }
        else { $z.Add((Sicherheits-Zeile $fw 'Rot' ((T 'aus für: {0}') -f ($aus -join ', ')))) }
    } catch { $z.Add((Sicherheits-Zeile $fw 'Grau' (T 'nicht abfragbar'))) }

    $uac = T 'Benutzerkontensteuerung'
    try {
        $p = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -ErrorAction Stop
        if ($p.EnableLUA -eq 0) { $z.Add((Sicherheits-Zeile $uac 'Rot' (T 'ausgeschaltet'))) }
        elseif ($p.ConsentPromptBehaviorAdmin -eq 0) { $z.Add((Sicherheits-Zeile $uac 'Gelb' (T 'an, aber Administratoren werden nie gefragt'))) }
        else { $z.Add((Sicherheits-Zeile $uac 'Gruen' (T 'an'))) }
    } catch { $z.Add((Sicherheits-Zeile $uac 'Grau' (T 'nicht abfragbar'))) }

    try {
        $bl = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction Stop
        if ("$($bl.ProtectionStatus)" -eq 'On') { $z.Add((Sicherheits-Zeile 'BitLocker' 'Gruen' ((T 'an ({0})') -f $bl.EncryptionMethod))) }
        else { $z.Add((Sicherheits-Zeile 'BitLocker' 'Gelb' (T 'aus (für Laptops empfohlen)'))) }
    } catch { $z.Add((Sicherheits-Zeile 'BitLocker' 'Grau' (T 'nicht verfügbar (z. B. Windows Home)'))) }

    try {
        $m = Get-MpComputerStatus -ErrorAction Stop
        if ("$($m.AMRunningMode)" -match 'Passive|SxS') { $z.Add((Sicherheits-Zeile 'Defender' 'Gelb' (T 'passiv, ein anderer Virenscanner ist aktiv'))) }
        else {
            if ($m.RealTimeProtectionEnabled) { $z.Add((Sicherheits-Zeile 'Defender' 'Gruen' (T 'Echtzeitschutz an'))) }
            else { $z.Add((Sicherheits-Zeile 'Defender' 'Rot' (T 'Echtzeitschutz aus'))) }
            $alter = [int]$m.AntivirusSignatureAge
            $ampel = if ($alter -gt 14) { 'Rot' } elseif ($alter -gt 7) { 'Gelb' } else { 'Gruen' }
            $z.Add((Sicherheits-Zeile (T 'Defender-Signaturen') $ampel ((T '{0} Tage alt') -f $alter)))
        }
    } catch { $z.Add((Sicherheits-Zeile 'Defender' 'Grau' (T 'nicht abfragbar (evtl. anderer Virenscanner)'))) }

    try {
        if (Confirm-SecureBootUEFI -ErrorAction Stop) { $z.Add((Sicherheits-Zeile 'Secure Boot' 'Gruen' (T 'an'))) }
        else { $z.Add((Sicherheits-Zeile 'Secure Boot' 'Gelb' (T 'aus'))) }
    } catch { $z.Add((Sicherheits-Zeile 'Secure Boot' 'Gelb' (T 'nicht abfragbar (Legacy-BIOS/CSM oder nicht unterstützt)'))) }

    try {
        $t = Get-Tpm -ErrorAction Stop
        if ($t.TpmPresent -and $t.TpmReady) { $z.Add((Sicherheits-Zeile 'TPM' 'Gruen' (T 'vorhanden und bereit'))) }
        elseif ($t.TpmPresent) { $z.Add((Sicherheits-Zeile 'TPM' 'Gelb' (T 'vorhanden, aber nicht bereit'))) }
        else { $z.Add((Sicherheits-Zeile 'TPM' 'Gelb' (T 'nicht vorhanden oder im BIOS aus'))) }
    } catch { $z.Add((Sicherheits-Zeile 'TPM' 'Grau' (T 'nicht abfragbar'))) }

    $smb = T 'SMB1-Protokoll'
    try {
        if ((Get-SmbServerConfiguration -ErrorAction Stop).EnableSMB1Protocol) { $z.Add((Sicherheits-Zeile $smb 'Rot' (T 'an (veraltet und unsicher)'))) }
        else { $z.Add((Sicherheits-Zeile $smb 'Gruen' (T 'aus'))) }
    } catch { $z.Add((Sicherheits-Zeile $smb 'Grau' (T 'nicht abfragbar'))) }

    return $z.ToArray()
}

function Modul-Sicherheit {
    $farben = @{ Gruen = 'Green'; Gelb = 'Yellow'; Rot = 'Red'; Grau = 'DarkGray' }
    $zeilen = @(Hole-Sicherheit)
    foreach ($z in $zeilen) {
        Write-Host ('  {0,-12} {1,-26} {2}' -f "[$(Ampel-Wort $z.Ampel)]", $z.Bereich, $z.Detail) -ForegroundColor $farben[$z.Ampel]
        if ($z.Ampel -eq 'Rot') { $script:Hinweise++ }
    }
    $rot = @($zeilen | Where-Object { $_.Ampel -eq 'Rot' }).Count
    if ($rot -eq 0) { Gut (T 'Keine roten Punkte.') }
    else { Info ((T '{0} rote Punkte. Einstellungen unter Windows-Sicherheit bzw. Systemsteuerung prüfen.') -f $rot) }
}

# Windows Update reparieren: Dienste stoppen, Update-Cache umbenennen, Dienste wieder starten (nur interaktiv)
function Modul-WUReparatur {
    $dienste = @('wuauserv', 'bits', 'cryptsvc', 'msiserver')
    $sd = Join-Path $env:WINDIR 'SoftwareDistribution'
    $cr = Join-Path $env:WINDIR 'System32\catroot2'
    Tabelle @(Get-Service -Name $dienste -ErrorAction SilentlyContinue) @('Name', 'DisplayName', 'Status')
    foreach ($o in $sd, $cr) { if (Test-Path -LiteralPath $o) { Info ((T '{0}: {1:N0} MB') -f $o, ((Ordner-Groesse $o) / 1MB)) } }
    Info (T 'Hilft, wenn Windows-Updates hängen oder immer wieder fehlschlagen. Installierte Updates bleiben erhalten; der Update-Verlauf in den Einstellungen ist danach leer.')
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    if (-not (JaNein (T 'Windows Update jetzt zurücksetzen?'))) { Info (T 'Nicht zurückgesetzt.'); return }

    $liefen = @(Get-Service -Name $dienste -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Running' } | ForEach-Object { $_.Name })
    foreach ($d in $dienste) {
        try { Stop-Service -Name $d -Force -ErrorAction Stop } catch { Hinweis ((T 'Dienst {0} ließ sich nicht stoppen: {1}') -f $d, $_.Exception.Message) }
    }
    foreach ($o in $sd, $cr) {
        if (-not (Test-Path -LiteralPath $o)) { continue }
        $alt = "$o.old"
        try {
            if (Test-Path -LiteralPath $alt) { Remove-Item -LiteralPath $alt -Recurse -Force -ErrorAction Stop }   # Rest vom letzten Mal
            Rename-Item -LiteralPath $o -NewName (Split-Path $alt -Leaf) -ErrorAction Stop
            Gut ((T '{0} umbenannt in {1}') -f $o, $alt)
        } catch { Hinweis ((T '{0} nicht umbenannt (evtl. ist ein Dienst wieder angelaufen): {1}') -f $o, $_.Exception.Message) }
    }
    foreach ($d in (@('cryptsvc', 'bits', 'wuauserv') + $liefen | Select-Object -Unique)) {
        try { Start-Service -Name $d -ErrorAction Stop } catch { Hinweis ((T 'Dienst {0} ließ sich nicht starten: {1}') -f $d, $_.Exception.Message) }
    }
    $script:NeustartEmpfohlen = $true
    Gut (T 'Windows Update zurückgesetzt. Nach dem Neustart erneut nach Updates suchen (Modul "Windows-Updates").')
    Info (T 'Die .old-Ordner werden beim nächsten Zurücksetzen gelöscht und können auch von Hand gelöscht werden.')
}

# Browser-Cache leeren (Edge, Chrome, Brave, Firefox) für den angemeldeten Benutzer. Lesezeichen, Passwörter usw. bleiben.
function Modul-Browser {
    $lokal = $env:LOCALAPPDATA
    $wurzel = [IO.Path]::GetPathRoot($lokal)
    if ($wurzel -and (Ist-Ausgeschlossen $wurzel.Substring(0, 1))) { Info ((T '{0} liegt auf einem ausgenommenen Laufwerk, übersprungen.') -f $lokal); return }
    $browser = @(
        @{ Name = 'Microsoft Edge';  Prozess = 'msedge';  Basis = (Join-Path $lokal 'Microsoft\Edge\User Data');            Art = 'Chromium' },
        @{ Name = 'Google Chrome';   Prozess = 'chrome';  Basis = (Join-Path $lokal 'Google\Chrome\User Data');             Art = 'Chromium' },
        @{ Name = 'Brave';           Prozess = 'brave';   Basis = (Join-Path $lokal 'BraveSoftware\Brave-Browser\User Data'); Art = 'Chromium' },
        @{ Name = 'Mozilla Firefox'; Prozess = 'firefox'; Basis = (Join-Path $lokal 'Mozilla\Firefox\Profiles');            Art = 'Firefox' }
    )
    $gesamt = [long]0; $gefunden = 0
    foreach ($b in $browser) {
        if (-not (Test-Path -LiteralPath $b.Basis)) { continue }
        $ordner = @(Get-ChildItem -LiteralPath $b.Basis -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $profil = $_.FullName
            if ($b.Art -eq 'Firefox') { $unter = @('cache2') }
            elseif ($_.Name -eq 'Default' -or $_.Name -like 'Profile *') { $unter = @('Cache', 'Code Cache', 'GPUCache') }
            else { $unter = @() }
            foreach ($u in $unter) { $p = Join-Path $profil $u; if (Test-Path -LiteralPath $p) { $p } }
        })
        if ($ordner.Count -eq 0) { continue }
        $gefunden++
        $vorher = [long]0; foreach ($o in $ordner) { $vorher += Ordner-Groesse $o }
        if ($NurAnzeigen) { Info ((T '{0}: {1:N1} MB Cache würden gelöscht.') -f $b.Name, ($vorher / 1MB)); $gesamt += $vorher; continue }
        if (Get-Process -Name $b.Prozess -ErrorAction SilentlyContinue) {
            if (-not (JaNein ((T '{0} läuft noch (evtl. nur im Hintergrund). Jetzt beenden? Offene Tabs kommen beim nächsten Start meist wieder.') -f $b.Name))) {
                Info ((T '{0}: übersprungen, weil er läuft.') -f $b.Name)
                continue
            }
            Get-Process -Name $b.Prozess -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 2
        }
        foreach ($o in $ordner) { Get-ChildItem -LiteralPath $o -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
        $nachher = [long]0; foreach ($o in $ordner) { $nachher += Ordner-Groesse $o }
        $gesamt += ($vorher - $nachher)
        Gut ((T '{0}: {1:N1} MB Cache gelöscht.') -f $b.Name, (($vorher - $nachher) / 1MB))
    }
    if ($gefunden -eq 0) { Info (T 'Kein Cache von Edge, Chrome, Brave oder Firefox gefunden.'); return }
    if ($NurAnzeigen) { Info ((T 'Zusammen: {0:N1} MB (Nur anzeigen, nichts gelöscht).') -f ($gesamt / 1MB)) }
    else { Gut ((T 'Zusammen: {0:N1} MB frei.') -f ($gesamt / 1MB)) }
    Info (T 'Gelöscht wird nur der Cache: Lesezeichen, Passwörter, Verlauf und Anmeldungen bleiben.')
}

# Support-Paket: alles Wichtige für eine Fehlersuche in einer ZIP-Datei im Berichtsordner
function Kopiere-Offen($quelle, $ziel) {   # liest auch Dateien, die gerade geschrieben werden (z. B. das laufende Protokoll)
    $ein = [IO.File]::Open($quelle, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try { $aus = [IO.File]::Create($ziel); try { $ein.CopyTo($aus) } finally { $aus.Dispose() } } finally { $ein.Dispose() }
}
function Modul-Supportpaket {
    $ordner = Berichtsordner
    $tmp = Join-Path $env:TEMP ('PCM-Support_{0:yyyyMMdd_HHmmss}' -f (Get-Date))
    try {
        New-Item -ItemType Directory -Path $tmp -Force -ErrorAction Stop | Out-Null
        New-Item -ItemType Directory -Path $ordner -Force -ErrorAction Stop | Out-Null
        Info (T 'Daten werden gesammelt (dauert etwa eine Minute) ...')
        foreach ($l in @(Get-ChildItem $logOrdner -Filter 'Wartung_*.log' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 5)) {
            try { Kopiere-Offen $l.FullName (Join-Path $tmp $l.Name) } catch { Info ((T '{0} nicht kopiert: {1}') -f $l.Name, $_.Exception.Message) }
        }
        foreach ($f in $cfgDatei, $verlaufDatei) { if (Test-Path -LiteralPath $f) { Copy-Item -LiteralPath $f -Destination $tmp -ErrorAction SilentlyContinue } }
        try { $basis = Schreibe-Bericht (Hole-Status ''); Copy-Item -LiteralPath "$basis.html", "$basis.json" -Destination $tmp -ErrorAction Stop }
        catch { Info ((T 'Statusbericht fehlt im Paket: {0}') -f $_.Exception.Message) }
        & systeminfo.exe /fo list 2>$null | Set-Content (Join-Path $tmp 'systeminfo.txt') -Encoding UTF8
        & ipconfig.exe /all 2>$null | Set-Content (Join-Path $tmp 'ipconfig.txt') -Encoding UTF8
        & pnputil.exe /enum-drivers 2>$null | Set-Content (Join-Path $tmp 'treiber.txt') -Encoding UTF8
        $schluessel = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
        Get-ItemProperty $schluessel -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName } |
            Select-Object DisplayName, DisplayVersion, Publisher, InstallDate | Sort-Object DisplayName -Unique |
            Export-Csv (Join-Path $tmp 'programme.csv') -NoTypeInformation -Encoding UTF8
        Get-WinEvent -FilterHashtable @{ LogName = 'System', 'Application'; Level = 1, 2; StartTime = (Get-Date).AddDays(-7) } -MaxEvents 300 -ErrorAction SilentlyContinue |
            Select-Object TimeCreated, LogName, ProviderName, Id, LevelDisplayName, Message |
            Export-Csv (Join-Path $tmp 'fehlerereignisse.csv') -NoTypeInformation -Encoding UTF8
        Get-CimInstance Win32_PnPEntity -ErrorAction SilentlyContinue | Where-Object { $_.ConfigManagerErrorCode -ne 0 } |
            Select-Object Name, DeviceID, ConfigManagerErrorCode |
            Export-Csv (Join-Path $tmp 'geraete-mit-problemen.csv') -NoTypeInformation -Encoding UTF8
        $zip = Join-Path $ordner ('Support_{0}_{1:yyyy-MM-dd_HHmm}.zip' -f $env:COMPUTERNAME, (Get-Date))
        Compress-Archive -Path (Join-Path $tmp '*') -DestinationPath $zip -Force -ErrorAction Stop
        Gut ((T 'Support-Paket gespeichert: {0}') -f $zip)
        Info (T 'Enthält Computername, Benutzername, Programmliste und Netzwerkdaten. Nur an Personen weitergeben, denen du vertraust.')
    } catch { Hinweis ((T 'Support-Paket nicht erstellt: {0}') -f $_.Exception.Message) }
    finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

# Größte Ordner auf dem Systemlaufwerk (nur Anzeige). Verknüpfungen/Junctions werden nicht verfolgt.
function Ordner-GroesseSchnell([string]$pfad) {
    $summe = [long]0
    $stapel = New-Object System.Collections.Generic.Stack[string]
    $stapel.Push($pfad)
    while ($stapel.Count -gt 0) {
        $d = New-Object IO.DirectoryInfo ($stapel.Pop())
        try { foreach ($f in $d.EnumerateFiles()) { $summe += $f.Length } } catch { }
        try {
            foreach ($u in $d.EnumerateDirectories()) {
                if (-not ($u.Attributes -band [IO.FileAttributes]::ReparsePoint)) { $stapel.Push($u.FullName) }
            }
        } catch { }
    }
    return $summe
}
function Modul-GrosseOrdner {
    $lw = $env:SystemDrive
    Info ((T 'Ordnergrößen auf {0} werden gemessen (kann einige Minuten dauern) ...') -f $lw)
    $ebene1 = New-Object System.Collections.Generic.List[object]
    $ebene2 = New-Object System.Collections.Generic.List[object]
    foreach ($o in @(Get-ChildItem -LiteralPath "$lw\" -Force -ErrorAction SilentlyContinue)) {
        if ($o.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
        if (-not $o.PSIsContainer) {   # z. B. pagefile.sys, hiberfil.sys
            if ($o.Length -ge 100MB) { $ebene1.Add([pscustomobject]@{ Ordner = $o.FullName; GB = [math]::Round($o.Length / 1GB, 2) }) }
            continue
        }
        $summe = [long]0
        try { foreach ($f in $o.EnumerateFiles()) { $summe += $f.Length } } catch { }
        foreach ($u in @(Get-ChildItem -LiteralPath $o.FullName -Directory -Force -ErrorAction SilentlyContinue)) {
            if ($u.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
            $g = Ordner-GroesseSchnell $u.FullName
            $summe += $g
            $ebene2.Add([pscustomobject]@{ Ordner = $u.FullName; GB = [math]::Round($g / 1GB, 2) })
        }
        $ebene1.Add([pscustomobject]@{ Ordner = $o.FullName; GB = [math]::Round($summe / 1GB, 2) })
    }
    $spalten = @(@{ n = (T 'Ordner'); e = { $_.Ordner } }, @{ n = 'GB'; e = { $_.GB } })
    Unter ((T 'Größte Einträge auf {0}\') -f $lw)
    Tabelle @($ebene1 | Sort-Object GB -Descending | Select-Object -First 10) $spalten
    Unter (T 'Größte Unterordner')
    Tabelle @($ebene2 | Sort-Object GB -Descending | Select-Object -First 15) $spalten
    Info (T 'Nur Anzeige, hier wird nichts gelöscht. Ordner ohne Zugriffsrechte fehlen, die Werte können daher etwas zu klein sein.')
    Info (T 'C:\Windows\WinSxS wirkt größer, als es ist (viele Dateien sind nur verlinkt). Aufräumen dort nur über das Modul "Aufräumen".')
}

# Autostart bewerten: fehlende Dateien und Signaturen prüfen
function Pfad-AusBefehl([string]$befehl, [string]$ort) {
    $b = [Environment]::ExpandEnvironmentVariables("$befehl".Trim())
    if (-not $b) { return $null }
    if ($ort -match 'Startup$' -and $b -notmatch '\\') {   # Eintrag im Autostart-Ordner: Befehl ist nur der Dateiname
        $ordner = if ($ort -match '^Common') { [Environment]::GetFolderPath('CommonStartup') } else { [Environment]::GetFolderPath('Startup') }
        $b = Join-Path $ordner $b
    }
    if ($b -match '^"([^"]+)"') { $p = $Matches[1] }
    elseif ($b -match '^(.+?\.(exe|com|bat|cmd|vbs|js|ps1|lnk|scr))(\s|,|$)') { $p = $Matches[1] }
    else { $p = ($b -split '\s+')[0] }
    if ($p -like '*.lnk' -and (Test-Path -LiteralPath $p)) {
        try { $ziel = (New-Object -ComObject WScript.Shell).CreateShortcut($p).TargetPath; if ($ziel) { $p = $ziel } } catch { }
    }
    if ($p -notmatch '\\') {   # nur ein Programmname, z. B. rundll32.exe: im Suchpfad nachsehen
        $c = Get-Command $p -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($c) { $p = $c.Source }
    }
    return $p
}
function Modul-Autostart {
    $eintraege = @(Get-CimInstance Win32_StartupCommand -ErrorAction SilentlyContinue)
    if ($eintraege.Count -eq 0) { Info (T 'Keine Autostart-Einträge gefunden.'); return }
    $txt = @{ Fehlt = T 'Datei fehlt'; Ohne = T 'nicht signiert'; Gut = T 'signiert'; Kaputt = T 'Signatur ungültig'; Unklar = T 'unbekannt' }
    $zeilen = foreach ($e in $eintraege) {
        $pfad = Pfad-AusBefehl $e.Command $e.Location
        $ampel = 'Grau'; $status = $txt.Unklar; $von = ''
        if ($pfad -and -not (Test-Path -LiteralPath $pfad)) { $ampel = 'Rot'; $status = $txt.Fehlt }
        elseif ($pfad) {
            $sig = $null
            try { $sig = Get-AuthenticodeSignature -LiteralPath $pfad -ErrorAction Stop } catch { }
            switch ("$($sig.Status)") {
                'Valid'     { $ampel = 'Gruen'; $status = $txt.Gut; if ("$($sig.SignerCertificate.Subject)" -match 'CN="?([^",]+)') { $von = $Matches[1] } }
                'NotSigned' { $ampel = 'Gelb'; $status = $txt.Ohne }
                ''          { }
                default     { $ampel = 'Rot'; $status = "$($txt.Kaputt) ($($sig.Status))" }
            }
        }
        [pscustomobject]@{ Name = $e.Name; Ort = $e.Location; Status = $status; Herausgeber = $von; Datei = $pfad; Ampel = $ampel }
    }
    $zeilen = @($zeilen | Sort-Object @{ e = { @{ Rot = 0; Gelb = 1; Grau = 2; Gruen = 3 }[$_.Ampel] } }, Name)
    Tabelle $zeilen @(
        @{ n = (T 'Name'); e = { $_.Name } }, @{ n = (T 'Status'); e = { $_.Status } },
        @{ n = (T 'Herausgeber'); e = { $_.Herausgeber } }, @{ n = (T 'Datei'); e = { $_.Datei } })
    $rot = @($zeilen | Where-Object { $_.Ampel -eq 'Rot' })
    $gelb = @($zeilen | Where-Object { $_.Ampel -eq 'Gelb' })
    foreach ($r in $rot) { Hinweis ((T 'Autostart "{0}": {1}. Eintrag im Task-Manager (Reiter Autostart) prüfen bzw. deaktivieren.') -f $r.Name, $r.Status) }
    if ($gelb.Count -gt 0) { Info ((T '{0} Einträge ohne digitale Signatur. Das ist nicht automatisch schlimm, aber unbekannte Einträge lieber prüfen.') -f $gelb.Count) }
    if ($rot.Count -eq 0) { Gut (T 'Keine fehlenden Dateien oder ungültigen Signaturen.') }
    Info (T 'Nur Anzeige, hier wird nichts geändert.')
}

# Akku-Bericht (nur Geräte mit Akku)
function Modul-Akku {
    if (@(Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue).Count -eq 0) { Info (T 'Kein Akku gefunden (z. B. Desktop-PC), nichts zu tun.'); return }
    try {
        $design = @(Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryStaticData -ErrorAction Stop)
        $voll = @(Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryFullChargedCapacity -ErrorAction Stop)
        for ($i = 0; $i -lt [math]::Min($design.Count, $voll.Count); $i++) {
            $d = [double]$design[$i].DesignedCapacity; $f = [double]$voll[$i].FullChargedCapacity
            if ($d -le 0) { Info (T 'Nennkapazität wird vom Gerät nicht gemeldet.'); continue }
            $proz = [math]::Round(100 * $f / $d)
            Info ((T 'Akku {0}: Nennkapazität {1:N0} mWh, voll geladen jetzt {2:N0} mWh = {3} %') -f ($i + 1), $d, $f, $proz)
            if ($proz -lt 60) { Hinweis (T 'Der Akku hat deutlich nachgelassen (unter 60 %). Ein Austausch lohnt sich wahrscheinlich.') }
            elseif ($proz -lt 80) { Info (T 'Der Akku hat etwas nachgelassen (unter 80 %). Nach einigen Jahren ist das normal.') }
            else { Gut (T 'Die Akku-Kapazität ist gut.') }
        }
    } catch { Info ((T 'Kapazität nicht direkt lesbar: {0}') -f $_.Exception.Message) }
    try {
        foreach ($c in @(Get-CimInstance -Namespace 'root\wmi' -ClassName BatteryCycleCount -ErrorAction Stop)) {
            if ($c.CycleCount -gt 0) { Info ((T 'Ladezyklen: {0}') -f $c.CycleCount) }
        }
    } catch { }
    try {
        $ordner = Berichtsordner
        New-Item -ItemType Directory -Path $ordner -Force -ErrorAction Stop | Out-Null
        $datei = Join-Path $ordner ('Akku_{0}_{1:yyyy-MM-dd}.html' -f $env:COMPUTERNAME, (Get-Date))
        & powercfg.exe /batteryreport /output "$datei" | Out-Null
        if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $datei)) { Gut ((T 'Ausführlicher Akku-Bericht von Windows: {0}') -f $datei) }
        else { Hinweis ((T 'powercfg /batteryreport meldet Code {0}.') -f $LASTEXITCODE) }
    } catch { Hinweis ((T 'Akku-Bericht nicht gespeichert: {0}') -f $_.Exception.Message) }
}

# Speichertest: Windows-Speicherdiagnose (mdsched.exe) starten, nur interaktiv
function Modul-Speichertest {
    $erg = Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'Microsoft-Windows-MemoryDiagnostics-Results' } -MaxEvents 1 -ErrorAction SilentlyContinue
    if ($erg) { Info ((T 'Letztes Ergebnis ({0:dd.MM.yyyy HH:mm}): {1}') -f $erg.TimeCreated, (("$($erg.Message)" -split "`r?`n")[0])) }
    else { Info (T 'Bisher kein Ergebnis eines Windows-Speichertests gefunden.') }
    Info (T 'Der Test läuft beim Neustart vor Windows (etwa 10 bis 30 Minuten). Danach startet Windows normal und zeigt das Ergebnis nach der Anmeldung.')
    if ($NurAnzeigen) { Info (T 'Übersprungen (Nur anzeigen).'); return }
    if (-not (JaNein (T 'Windows-Speicherdiagnose jetzt öffnen?'))) { Info (T 'Nicht gestartet.'); return }
    Warne-BitLocker
    try {
        Start-Process -FilePath (Join-Path $env:WINDIR 'System32\mdsched.exe') -ErrorAction Stop
        Gut (T 'Speicherdiagnose geöffnet. Im Fenster wählen: sofort neu starten und testen, oder beim nächsten Start testen.')
    } catch { Hinweis ((T 'Speicherdiagnose nicht startbar: {0}') -f $_.Exception.Message) }
}

# Verlauf: freier Platz und Hinweise je Lauf (Dokumente\Wartung-Logs\verlauf.json, max. 50 Einträge)
function Lade-Verlauf {
    try { $j = Get-Content -LiteralPath $verlaufDatei -Raw -ErrorAction Stop | ConvertFrom-Json } catch { return }
    foreach ($e in $j) { $e }
}
function Neuer-Verlaufseintrag($module, $hinweise, $fehler) {
    $lw = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{ Laufwerk = $_.DeviceID; FreiGB = [math]::Round($_.FreeSpace / 1GB, 1) } })
    [pscustomobject]@{ Zeit = (Get-Date).ToString('yyyy-MM-dd HH:mm'); Computer = $env:COMPUTERNAME; Module = $module; Hinweise = $hinweise; Fehler = $fehler; Laufwerke = $lw }
}
function Speichere-Verlauf($eintrag) {
    $alle = @(@(Lade-Verlauf) + @($eintrag) | Select-Object -Last 50)
    try { ConvertTo-Json -InputObject $alle -Depth 4 | Set-Content -LiteralPath $verlaufDatei -Encoding UTF8 -ErrorAction Stop }
    catch { Hinweis ((T 'Verlauf nicht gespeichert: {0}') -f $_.Exception.Message) }
}
function Zeige-Vergleich {
    $j = $script:VerlaufJetzt; $v = $script:VerlaufVorher
    if (-not $j) { return }
    if (-not $v) { Info (T 'Verlauf: erster gespeicherter Lauf. Ab dem nächsten Lauf gibt es hier einen Vergleich.'); return }
    Info ((T 'Vergleich mit dem letzten Lauf ({0}):') -f $v.Zeit)
    foreach ($l in @($j.Laufwerke)) {
        $alt = @($v.Laufwerke) | Where-Object { $_.Laufwerk -eq $l.Laufwerk } | Select-Object -First 1
        if ($alt) { Info ((T '  {0} frei: {1} GB (vorher {2} GB, Änderung {3:+0.0;-0.0;0.0} GB)') -f $l.Laufwerk, $l.FreiGB, $alt.FreiGB, ([double]$l.FreiGB - [double]$alt.FreiGB)) }
        else { Info ((T '  {0} frei: {1} GB (neu)') -f $l.Laufwerk, $l.FreiGB) }
    }
    if ("$($v.Module)" -eq "$($j.Module)") { Info ((T '  Hinweise: {0} (vorher {1}, gleiche Module)') -f $j.Hinweise, $v.Hinweise) }
}

# ---------------------------------------------------------------
# Startoptionen: Safe Mode (3 Varianten), UEFI/BIOS, erweiterte Startoptionen, Startprotokoll, F8-Menü
# ---------------------------------------------------------------
function Warne-BitLocker {
    try {
        if ((Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction Stop).ProtectionStatus -eq 'On') {
            Hinweis (T 'BitLocker ist aktiv: Windows kann nach dem Recovery-Key fragen. Key bereithalten!')
        }
    } catch { }
}

function Starte-Neu([string[]]$shutdownArgs, [string]$grund, [switch]$FlagGesetzt) {
    Info "$grund."
    if (-not (JaNein (T 'Jetzt neu starten?'))) {
        if ($FlagGesetzt) { Info (T 'Kein Neustart. Das gesetzte Flag bleibt aktiv, bis du es zurücksetzt (Neustart-Optionen, Punkt [8]).') }
        else { Info (T 'Kein Neustart.') }
        return
    }
    Info (T 'Neustart in 10 Sekunden (abbrechen: shutdown /a).')
    try { Stop-Transcript | Out-Null } catch { }
    & shutdown.exe @shutdownArgs /t 10 /c ((T 'Wartung: {0}') -f $grund)
    if ($LASTEXITCODE -ne 0) { Hinweis ((T 'shutdown meldet Code {0} (Option auf diesem System nicht verfügbar?).') -f $LASTEXITCODE) }
}

function Setze-SafeMode($art, $text) {   # art: minimal | network | cmd
    Warne-BitLocker
    bcdedit /set '{current}' safeboot $(if ($art -eq 'network') { 'network' } else { 'minimal' }) | Out-Null
    if ($LASTEXITCODE -ne 0) { Hinweis (T 'Fehler beim Setzen des Flags.'); return }
    if ($art -eq 'cmd') {
        bcdedit /set '{current}' safebootalternateshell yes | Out-Null
        if ($LASTEXITCODE -ne 0) { Hinweis (T 'Fehler beim Setzen des Flags.'); return }
    }
    elseif (Get-BcdValue 'safebootalternateshell') { bcdedit /deletevalue '{current}' safebootalternateshell | Out-Null }
    Gut ((T 'Nächster Start: {0}.') -f $text)
    Hinweis (T 'Das Flag bleibt, bis du es zurücksetzt (Neustart-Optionen, Punkt [8])!')
    Starte-Neu @('/r') $text -FlagGesetzt
}

function Setze-StartFlagsZurueck {
    $gesetzt = @('safeboot', 'safebootalternateshell', 'bootlog') | Where-Object { $w = Get-BcdValue $_; $w -and $w -ine 'No' }
    if (@($gesetzt).Count -eq 0) {
        if ($env:SAFEBOOT_OPTION) { Info (T 'Kein dauerhaftes Flag (einmaliger Safe-Mode-Start). Ein normaler Neustart genügt.'); Starte-Neu @('/r') (T 'Normaler Neustart') }
        else { Info (T 'Nichts zu tun: kein Startflag gesetzt.') }
        return
    }
    foreach ($k in $gesetzt) { bcdedit /deletevalue '{current}' $k | Out-Null }
    $rest = @(@($gesetzt) | Where-Object { $w = Get-BcdValue $_; $w -and $w -ine 'No' })   # nachprüfen, sonst droht eine Safe-Mode-Schleife
    if ($rest.Count -gt 0) { Hinweis ((T 'Startflags konnten nicht entfernt werden: {0}. Kein Neustart.') -f ($rest -join ', ')); return }
    Gut ((T 'Startflags entfernt: {0}. Nächster Start = Normal.') -f (@($gesetzt) -join ', '))
    Starte-Neu @('/r') (T 'Normaler Neustart')
}

function Schalte-Bootlog {
    if ((Get-BcdValue 'bootlog') -ieq 'yes') { bcdedit /deletevalue '{current}' bootlog | Out-Null; $ok = (T 'Startprotokoll aus.') }
    else { bcdedit /set '{current}' bootlog yes | Out-Null; $ok = (T 'Startprotokoll an (ab dem nächsten Start, Datei: %windir%\ntbtlog.txt).') }
    if ($LASTEXITCODE -eq 0) { Gut $ok } else { Hinweis (T 'Fehler beim Setzen des Flags.') }
}

function Schalte-F8Menue {
    if ((Get-BcdValue 'bootmenupolicy') -ieq 'legacy') { bcdedit /set '{current}' bootmenupolicy standard | Out-Null; $ok = (T 'Altes F8-Bootmenü aus (Standard).') }
    else {
        bcdedit /set '{current}' bootmenupolicy legacy | Out-Null
        $ok = (T 'Altes F8-Bootmenü an. Auf schnellen UEFI/SSD-Systemen ist F8 oft schwer zu treffen; "Erweiterte Startoptionen" (Punkt [5]) ist zuverlässiger.')
    }
    if ($LASTEXITCODE -eq 0) { Gut $ok } else { Hinweis (T 'Fehler beim Setzen des Flags.') }
}

function Fuehre-Startmodus($name) {
    switch ($name) {
        'SafeMinimal'  { Setze-SafeMode 'minimal' (T 'Abgesicherter Modus (nur Windows-Standardtreiber)') }
        'SafeNetzwerk' { Setze-SafeMode 'network' (T 'Abgesicherter Modus mit Netzwerk') }
        'SafeEingabe'  { Setze-SafeMode 'cmd' (T 'Abgesicherter Modus mit Eingabeaufforderung') }
        'Firmware'     { Starte-Neu @('/r', '/fw') (T 'Neustart ins UEFI/BIOS-Setup') }
        'Erweitert'    {
            Warne-BitLocker
            Info (T 'Dort: Problembehandlung > Erweiterte Optionen > Starteinstellungen (Safe-Mode-Varianten, Startprotokoll, niedrige Auflösung, Treibersignatur-Prüfung aus) oder UEFI-Firmwareeinstellungen.')
            Starte-Neu @('/r', '/o') (T 'Neustart in die erweiterten Startoptionen')
        }
        'Normal'       { Setze-StartFlagsZurueck }
    }
}

# Win11Debloat: offizielles Release-ZIP, fest auf Version und Prüfsumme gebunden
$script:DebloatUrl = 'https://github.com/Raphire/Win11Debloat/releases/download/2026.12.09/Win11Debloat.zip'
$script:DebloatSha = '6bf14f2dbb1a243ced370064f99a7f5505a5b31f05c7e9903611e475d0e2ed45'
function Hole-DebloatPaket([string]$ziel) {
    # Liegt Win11Debloat.zip neben dieser Datei (z. B. auf dem USB-Stick), wird sie benutzt, sonst von GitHub geladen
    $lokal = Join-Path $PSScriptRoot 'Win11Debloat.zip'
    if (Test-Path -LiteralPath $lokal) { Info ((T 'Benutze {0}') -f $lokal); $bytes = [IO.File]::ReadAllBytes($lokal) }
    else { Info (T 'Lade Win11Debloat von GitHub ...'); $bytes = Lade-Bytes $script:DebloatUrl 0 120000 }
    $ist = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes)) -replace '-', '').ToLower()
    if ($ist -ne $script:DebloatSha) { throw (T 'Die Prüfsumme von Win11Debloat stimmt nicht, es wird nicht gestartet.') }
    if (Test-Path -LiteralPath $ziel) { Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue }
    New-Item -ItemType Directory -Path $ziel -Force | Out-Null
    $zip = Join-Path $ziel 'paket.zip'
    [IO.File]::WriteAllBytes($zip, $bytes)
    Expand-Archive -LiteralPath $zip -DestinationPath $ziel -Force   # wie Win11Debloats eigenes Get.ps1
    $haupt = Get-ChildItem -LiteralPath $ziel -Recurse -Filter 'Win11Debloat.ps1' -File | Select-Object -First 1
    if (-not $haupt) { throw (T 'Win11Debloat.ps1 fehlt im Paket.') }
    return $haupt.FullName
}

function Modul-Debloat {
    if ($Unbeaufsichtigt) { Hinweis (T 'Nur interaktiv verfügbar.'); return }
    if ($NurAnzeigen)     { Info (T 'Übersprungen (Nur anzeigen).'); return }
    if ([Environment]::OSVersion.Version.Build -lt 22000) {
        Hinweis (T 'Win11Debloat ist für Windows 11 gedacht, dieses System ist älter.')
        if (-not (JaNein (T 'Trotzdem fortfahren?'))) { return }
    }
    Info (T 'Win11Debloat entfernt vorinstallierte Apps und schaltet Telemetrie, Werbung und KI-Funktionen ab.')
    Info (T 'Die Änderungen lassen sich meist rückgängig machen; ein Wiederherstellungspunkt wird mit angelegt.')
    Write-Host ''
    Write-Host (T '  [1] Oberfläche öffnen        Einstellungen und Apps im Fenster auswählen (empfohlen)')
    Write-Host (T '  [2] Konsolenmenü             gleiche Auswahl ohne Fenster')
    Write-Host (T '  [3] Standardprofil           Standard-Tweaks + Standard-Apps entfernen, ohne weitere Rückfrage')
    Write-Host (T '  [4] Standardprofil (leicht)  wie [3], aber ohne App-Entfernung')
    Write-Host (T '  [0] Zurück')
    $varianten = @{ '1' = @(); '2' = @('-CLI'); '3' = @('-RunDefaults', '-Silent'); '4' = @('-RunDefaultsLite', '-Silent') }
    $wahl = (Read-Host (T 'Auswahl')).Trim()
    if (-not $varianten.ContainsKey($wahl)) { Info (T 'Abgebrochen.'); return }
    $argumente = @($varianten[$wahl])
    if ($argumente -contains '-Silent' -and -not (JaNein (T 'Standardprofil jetzt ohne weitere Rückfrage anwenden?'))) { Info (T 'Abgebrochen.'); return }
    # Sprache der Wartung an Win11Debloat weitergeben (wirkt auf das Fenster)
    $argumente += @('-Language', $(if ($script:AktSprache -eq 'de') { 'de-DE' } else { 'en-US' }))

    $ziel = Join-Path $env:TEMP 'Wartung-Win11Debloat'
    try {
        $skript = Hole-DebloatPaket $ziel
        Gut (T 'Paket geprüft und entpackt.')
        # Win11Debloat läuft nur unter Windows PowerShell 5.1 (nicht unter pwsh 7), daher fest powershell.exe
        $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $skript @argumente
        if ($LASTEXITCODE -ne 0) { Hinweis ((T 'Win11Debloat wurde mit Code {0} beendet.') -f $LASTEXITCODE) }
        else {
            Gut (T 'Win11Debloat beendet.')
            $script:NeustartEmpfohlen = $true
        }
        Info ((T 'Sicherungen, Protokolle und letzte Einstellungen von Win11Debloat: {0}') -f "$env:LOCALAPPDATA\Win11Debloat")
    } finally {
        Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Hole-Firmwareeintraege {
    # Liefert die UEFI-Booteinträge (ohne Windows selbst, USB, Netzwerk, Shell) aus bcdedit /enum firmware.
    $ausgabe = (bcdedit /enum firmware | Out-String) -replace "`r", ''
    $liste = @()
    foreach ($block in ($ausgabe -split "\n\s*\n")) {
        $zeilen = @($block -split "\n" | Where-Object { $_.Trim() })
        $i = 0; while ($i -lt $zeilen.Count -and $zeilen[$i] -notmatch '^-{3,}') { $i++ }
        if ($i + 1 -ge $zeilen.Count) { continue }
        if ($zeilen[$i + 1] -notmatch '(\{[0-9a-fA-F-]{36}\})') { continue }
        $guid = $Matches[1]
        $name = $null
        foreach ($z in $zeilen) { if ($z -match '^(description|beschreibung)\s+(.+)$') { $name = $Matches[2].Trim(); break } }
        if (-not $name) { continue }
        if ($name -match '(?i)windows boot manager|windows-start-manager|usb|pxe|network|netzwerk|ipv4|ipv6|shell|cd-?rom|dvd') { continue }
        $liste += [pscustomobject]@{ Guid = $guid; Name = $name }
    }
    return ,$liste
}

function Starte-AnderesSystem {
    $eintraege = Hole-Firmwareeintraege
    if ($eintraege.Count -eq 0) {
        Hinweis (T 'Kein anderes System im UEFI gefunden (nur UEFI-Systeme; die zweite SSD muss eingebaut sein).')
        Info (T 'Alternative: beim Einschalten das Bootmenü der Hauptplatine öffnen (oft F8, F11 oder F12).')
        return
    }
    $n = 0
    foreach ($e in $eintraege) { $n++; Write-Host ("  [{0}] {1}" -f $n, $e.Name) }
    Write-Host (T '  [0] Zurück')
    $wahl = Read-Host (T 'Auswahl')
    if ($wahl -notmatch '^\d+$' -or [int]$wahl -lt 1 -or [int]$wahl -gt $eintraege.Count) { return }
    $ziel = $eintraege[[int]$wahl - 1]
    & bcdedit /set '{fwbootmgr}' bootsequence $ziel.Guid | Out-Null
    if ($LASTEXITCODE -ne 0) { Hinweis ((T 'bcdedit meldet Code {0}. Bootmenü der Hauptplatine benutzen (oft F8, F11 oder F12).') -f $LASTEXITCODE); return }
    Gut ((T 'Nur der nächste Start geht nach "{0}". Danach startet wieder Windows.') -f $ziel.Name)
    Info (T 'Tipp bei Dual-Boot mit Linux/SteamOS: Geht die Uhr in Windows danach falsch, hilft (als Administrator): reg add HKLM\SYSTEM\CurrentControlSet\Control\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f')
    Starte-Neu @('/r') ((T 'Neustart in "{0}"') -f $ziel.Name)
}

function Modul-Startoptionen {
    if ($Unbeaufsichtigt) { Hinweis (T 'Nur interaktiv verfügbar.'); return }
    $sf = Get-BcdValue 'safeboot'
    if ($sf -and (Get-BcdValue 'safebootalternateshell') -ieq 'Yes') { $sf = (T '{0} + Eingabeaufforderung') -f $sf }
    Info ((T 'Aktuell läuft:   {0}') -f $(if ($env:SAFEBOOT_OPTION) { (T 'ABGESICHERT ({0})') -f $env:SAFEBOOT_OPTION } else { T 'Normal' }))
    Info ((T 'Safe-Mode-Flag: {0}') -f $(if ($sf) { $sf } else { T 'nicht gesetzt' }))
    Info ((T 'Startprotokoll: {0}') -f $(if ((Get-BcdValue 'bootlog') -ieq 'Yes') { T 'an' } else { T 'aus' }))
    Info ((T 'F8-Bootmenü:    {0}') -f $(if ((Get-BcdValue 'bootmenupolicy') -ieq 'legacy') { T 'an' } else { T 'aus' }))
    Write-Host ''
    Write-Host (T '  [1] Abgesicherter Modus minimal        nur Windows-Standardtreiber, kein Netzwerk')
    Write-Host (T '  [2] Abgesicherter Modus mit Netzwerk   Standardtreiber + Netzwerktreiber')
    Write-Host (T '  [3] Abgesicherter Modus mit Eingabeaufforderung')
    Write-Host (T '  [4] UEFI/BIOS-Setup                    Neustart direkt in die Firmware (nur UEFI-Systeme)')
    Write-Host (T '  [5] Erweiterte Startoptionen           Windows-RE: Starteinstellungen, Eingabeaufforderung, Wiederherstellung')
    Write-Host (T '  [6] Startprotokoll ein/aus             schreibt die geladenen Treiber nach %windir%\ntbtlog.txt')
    Write-Host (T '  [7] Altes F8-Bootmenü ein/aus')
    Write-Host (T '  [8] Normal starten                     Startflags (Safe Mode, Startprotokoll) entfernen + Neustart')
    Write-Host (T '  [9] Einmalig anderes System starten    z. B. SteamOS oder Linux auf einer zweiten SSD')
    Write-Host (T '  [0] Zurück')
    switch (Read-Host (T 'Auswahl')) {
        '1' { Fuehre-Startmodus 'SafeMinimal' }
        '2' { Fuehre-Startmodus 'SafeNetzwerk' }
        '3' { Fuehre-Startmodus 'SafeEingabe' }
        '4' { Fuehre-Startmodus 'Firmware' }
        '5' { Fuehre-Startmodus 'Erweitert' }
        '6' { Schalte-Bootlog }
        '7' { Schalte-F8Menue }
        '8' { Fuehre-Startmodus 'Normal' }
        '9' { Starte-AnderesSystem }
    }
}

# ---------------------------------------------------------------
# 5. Ablaufsteuerung: Auswahl, Menü, Zusammenfassung
# ---------------------------------------------------------------
function Loese-Auswahl($eingabe) {
    $ids = @()
    foreach ($e in (@($eingabe) | ForEach-Object { "$_" -split '[,;\s]+' } | Where-Object { $_ })) {
        switch -Regex ($e) {
            '^standard$' { $ids += @($script:Registry | Where-Object { $_.Standard }).Id; break }
            '^komplett$' { $ids += @($script:Registry | Where-Object { -not $_.Interaktiv }).Id; break }
            default {
                $m = $script:Registry | Where-Object { $_.Id -ieq $e }
                if ($m) { $ids += $m.Id } else { Hinweis ((T 'Unbekanntes Modul: {0}') -f $e) }
            }
        }
    }
    return @($ids | Select-Object -Unique)
}

# ---------------------------------------------------------------
# Selbst-Update: neue Fassung von GitHub holen, prüfen, alte Datei als .bak behalten
# ---------------------------------------------------------------
function Versions-Teile([string]$v) { return @([regex]::Matches("$v", '\d+') | ForEach-Object { [int64]$_.Value }) }
function Ist-Neuer([string]$neu, [string]$alt) {
    $a = @(Versions-Teile $neu); $b = @(Versions-Teile $alt)
    for ($i = 0; $i -lt [math]::Max($a.Count, $b.Count); $i++) {
        $x = if ($i -lt $a.Count) { $a[$i] } else { 0 }
        $y = if ($i -lt $b.Count) { $b[$i] } else { 0 }
        if ($x -ne $y) { return ($x -gt $y) }
    }
    return $false
}
function Lade-Bytes([string]$url, [int]$bis = 0, [int]$zeitMs = 15000) {
    # bis > 0: nur den Anfang der Datei laden (reicht für die Versionsnummer)
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.Timeout = $zeitMs; $req.ReadWriteTimeout = $zeitMs; $req.UserAgent = 'PC-Maintenance-Updater'
    if ($bis -gt 0) { $req.AddRange(0, $bis) }
    $antwort = $req.GetResponse()
    try {
        $ms = New-Object IO.MemoryStream
        $antwort.GetResponseStream().CopyTo($ms)
        return , $ms.ToArray()
    } finally { $antwort.Close() }
}
function Version-AusText([string]$text) {
    if ($text -match "(?m)^\`$script:Version\s*=\s*'([^']+)'") { return $Matches[1] }
    return $null
}
function Hole-OnlineVersion([int]$zeitMs = 15000) {
    $kopf = [Text.Encoding]::UTF8.GetString((Lade-Bytes ($script:RepoRoh + 'Wartung.ps1') 32767 $zeitMs))
    return (Version-AusText $kopf)
}
function Pruefe-UpdateStill {
    # einmal am Tag beim Start des Menüs, höchstens ein paar Sekunden; Fehler (kein Internet) werden ignoriert
    if (-not $script:Cfg.UpdatePruefung) { return }
    $heute = (Get-Date).ToString('yyyy-MM-dd')
    if ($script:Cfg.UpdateGeprueft -eq $heute) { return }
    try {
        $online = Hole-OnlineVersion 4000
        $script:Cfg.UpdateVerfuegbar = $(if ($online -and (Ist-Neuer $online $script:Version)) { $online } else { $null })
        $script:Cfg.UpdateGeprueft = $heute
        [void](Speichere-Cfg)
    } catch { }
}
function Pruefe-NeueDatei([byte[]]$bytes, [string]$version) {
    # Gibt $null zurück, wenn die Datei in Ordnung ist, sonst den Grund
    if ($bytes.Length -lt 100000) { return (T 'Datei zu klein (Download unvollständig?).') }
    if ($bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) { return (T 'Kennung UTF-8 mit BOM fehlt.') }
    $text = [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    if ((Version-AusText $text) -ne $version) { return (T 'Versionsnummer in der Datei passt nicht.') }
    $tokens = $null; $fehler = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$tokens, [ref]$fehler)
    if (@($fehler).Count -gt 0) { return ((T 'Syntaxfehler in der neuen Datei: {0}') -f $fehler[0].Message) }
    if ($text -notmatch 'function Modul-Treiber') { return (T 'Datei sieht nicht wie PC Maintenance aus.') }
    return $null
}
function Selbst-Update([switch]$Neustart) {
    Schritt (T 'Selbst-Update')
    $ziel = $PSCommandPath
    $ordner = Split-Path -Parent $ziel
    try { $online = Hole-OnlineVersion }
    catch { Hinweis ((T 'Online-Version nicht abrufbar (Internet?): {0}') -f $_.Exception.Message); return }
    if (-not $online) { Hinweis (T 'Online-Version nicht erkennbar, nichts geändert.'); return }
    Info ((T 'Installiert: {0}   Auf GitHub: {1}') -f $script:Version, $online)
    $script:Cfg.UpdateGeprueft = (Get-Date).ToString('yyyy-MM-dd')
    if (-not (Ist-Neuer $online $script:Version)) {
        $script:Cfg.UpdateVerfuegbar = $null; [void](Speichere-Cfg)
        Gut (T 'PC Maintenance ist aktuell.'); return
    }
    $script:Cfg.UpdateVerfuegbar = $online; [void](Speichere-Cfg)
    if ($NurAnzeigen) { Info (T 'Nur anzeigen: nichts installiert.'); return }
    if ((Test-Path -LiteralPath (Join-Path $ordner '.git')) -or (Test-Path -LiteralPath (Join-Path (Split-Path -Parent $ordner) '.git'))) {
        Info (T 'Dieser Ordner ist ein Git-Klon. Bitte dort mit "git pull" aktualisieren, damit Git nicht durcheinanderkommt.'); return
    }
    $frage = (T 'Version {0} jetzt herunterladen und installieren?') -f $online
    if (-not (($SelbstUpdate -and $Unbeaufsichtigt) -or (JaNein $frage))) { Info (T 'Nicht aktualisiert.'); return }
    try {
        Info (T 'Lade herunter ...')
        $neu = Lade-Bytes ($script:RepoRoh + 'Wartung.ps1') 0 120000
        $bat = Lade-Bytes ($script:RepoRoh + 'Start-Wartung.bat') 0 30000
    } catch { Hinweis ((T 'Download fehlgeschlagen: {0}') -f $_.Exception.Message); return }
    $grund = Pruefe-NeueDatei $neu $online
    if ($grund) { Hinweis ((T 'Neue Datei abgelehnt, nichts geändert: {0}') -f $grund); return }
    try {
        Copy-Item -LiteralPath $ziel -Destination "$ziel.bak" -Force -ErrorAction Stop
        [IO.File]::WriteAllBytes("$ziel.neu", $neu)
        Move-Item -LiteralPath "$ziel.neu" -Destination $ziel -Force -ErrorAction Stop
        try { Unblock-File -LiteralPath $ziel -ErrorAction SilentlyContinue } catch { }
        $batPfad = Join-Path $ordner 'Start-Wartung.bat'
        if ([Text.Encoding]::ASCII.GetString($bat) -match 'Wartung\.ps1') {
            [IO.File]::WriteAllBytes($batPfad, $bat)
            try { Unblock-File -LiteralPath $batPfad -ErrorAction SilentlyContinue } catch { }
        }
    } catch {
        Hinweis ((T 'Installation fehlgeschlagen: {0}') -f $_.Exception.Message)
        if ((Test-Path -LiteralPath "$ziel.bak") -and -not (Test-Path -LiteralPath $ziel)) { Copy-Item -LiteralPath "$ziel.bak" -Destination $ziel -Force }
        return
    }
    $script:Cfg.UpdateVerfuegbar = $null; [void](Speichere-Cfg)
    Gut ((T 'Version {0} installiert. Die alte Fassung liegt als {1}.') -f $online, "$ziel.bak")
    if ($Neustart) {
        Info (T 'PC Maintenance startet neu ...')
        Start-Sleep -Seconds 2
        try { Stop-Transcript | Out-Null } catch { }
        Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$ziel`"")
        exit
    }
}

function Zeige-Kopf {
    Write-Host ('PC Maintenance ' + $script:Version) -ForegroundColor White
    try {
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
        $frei = (Get-PSDrive -Name $env:SystemDrive.TrimEnd(':') -ErrorAction Stop).Free / 1GB
        Write-Host ((T '  {0}  |  {1} (Build {2})  |  Uptime {3:N1} Tage  |  {4}: {5:N0} GB frei') -f
            $env:COMPUTERNAME, $os.Caption, $os.BuildNumber, ((Get-Date) - $os.LastBootUpTime).TotalDays, $env:SystemDrive, $frei) -ForegroundColor DarkGray
    } catch { }
    Write-Host ((T '  Letzter Lauf: {0}') -f (Letzter-Lauf)) -ForegroundColor DarkGray
    if ($script:Aus.Count -gt 0) { Write-Host ((T '  Ausgenommene Laufwerke: {0}') -f (($script:Aus | ForEach-Object { "${_}:" }) -join ', ')) -ForegroundColor DarkGray }
    Write-Host (T '  Sprache: Deutsch (ändern unter [E])') -ForegroundColor DarkGray
    if ($script:Cfg.UpdateVerfuegbar -and (Ist-Neuer $script:Cfg.UpdateVerfuegbar $script:Version)) {
        Write-Host ((T '  Neue Version {0} verfügbar: [U] Update') -f $script:Cfg.UpdateVerfuegbar) -ForegroundColor Yellow
    }
}

function Bearbeite-Einstellungen {
    Clear-Host
    Write-Host (T 'Einstellungen') -ForegroundColor White
    Write-Host ''
    Write-Host (T '1) Laufwerke von der Wartung ausnehmen') -ForegroundColor White
    $txtAus = T 'ausgenommen'; $txtJa = T 'ja'
    Tabelle @(Get-Volume -ErrorAction SilentlyContinue | Where-Object { $_.DriveLetter -and $_.DriveType -eq 'Fixed' }) @(
        'DriveLetter', 'FileSystemLabel', 'FileSystem', @{ n = (T 'Gesamt GB'); e = { [math]::Round($_.Size / 1GB, 1) } },
        @{ n = (T 'Wartung?'); e = { if (Ist-Ausgeschlossen $_.DriveLetter) { $txtAus } else { $txtJa } } })
    Write-Host ''
    Write-Host (T 'Ausgenommene Laufwerke bekommen kein chkdsk, kein TRIM/Defrag, keine Temp-Bereinigung und keinen geleerten Papierkorb.')
    Write-Host ((T 'Dauerhaft gespeichert: {0}') -f $(if ($script:Cfg.Ausgenommen.Count -gt 0) { $script:Cfg.Ausgenommen -join ', ' } else { T 'keine' }))
    $eingabe = Read-Host (T 'Neue Liste (z. B. E oder E,F; - = keine; Enter = unverändert)')
    if (-not [string]::IsNullOrWhiteSpace($eingabe)) {
        $neu = @(if ($eingabe.Trim() -ne '-') { Normalisiere-Laufwerke $eingabe })
        if ($eingabe.Trim() -ne '-' -and $neu.Count -eq 0) { Hinweis (T 'Keine gültigen Laufwerksbuchstaben erkannt, nichts geändert.') }
        else {
            $script:Cfg.Ausgenommen = $neu
            if (Speichere-Cfg) { Aktualisiere-Ausnahmen; Gut ((T 'Gespeichert. Ausgenommen: {0}') -f $(if ($neu.Count -gt 0) { $neu -join ', ' } else { T 'keine' })) }
            else { Hinweis (T 'Einstellungen konnten nicht gespeichert werden.') }
        }
    }

    Write-Host ''
    Write-Host (T '2) Aufbewahrung: was bei jedem Start automatisch gelöscht wird') -ForegroundColor White
    Write-Host ((T 'Aktuell: Logs {0} Tage (die 3 neuesten bleiben), Treiber-Sicherungen max. {1} Stück / {2} Tage (die neueste bleibt immer).') -f $script:Cfg.LogTage, $script:Cfg.BackupAnzahl, $script:Cfg.BackupTage)
    $geaendert = $false
    foreach ($e in @(@('LogTage', 'Logs behalten (Tage)'), @('BackupAnzahl', 'Treiber-Sicherungen behalten (Anzahl)'), @('BackupTage', 'Treiber-Sicherungen behalten (Tage)'))) {
        $w = Read-Host ((T '{0} [{1}] (Enter = unverändert)') -f (T $e[1]), $script:Cfg[$e[0]])
        if ([string]::IsNullOrWhiteSpace($w)) { continue }
        $zahl = 0
        if ([int]::TryParse($w.Trim(), [ref]$zahl) -and $zahl -ge 1) { $script:Cfg[$e[0]] = $zahl; $geaendert = $true }
        else { Hinweis (T 'Ungültige Eingabe (ganze Zahl ab 1), nichts geändert.') }
    }
    Write-Host ''
    Write-Host (T '3) Berichtsordner für den Export (z. B. E:\Wartung-Berichte auf dem USB-Stick)') -ForegroundColor White
    $bo = Read-Host ((T 'Ordner [{0}] (- = Standard, Enter = unverändert)') -f $(if ($script:Cfg.BerichtOrdner) { $script:Cfg.BerichtOrdner } else { T 'Standard' }))
    if (-not [string]::IsNullOrWhiteSpace($bo)) { $script:Cfg.BerichtOrdner = $(if ($bo.Trim() -eq '-') { $null } else { $bo.Trim().Trim('"') }); $geaendert = $true }

    Write-Host ''
    Write-Host (T '4) Sprache') -ForegroundColor White
    Write-Host ((T 'Aktuell: {0}') -f $(switch ($script:Cfg.Sprache) { 'de' { T 'Deutsch' } 'en' { T 'Englisch' } default { T 'automatisch (Windows-Sprache)' } }))
    $sp = (Read-Host (T 'A = automatisch, D = Deutsch, EN = Englisch (Enter = unverändert)')).Trim()
    $neueSprache = switch -Regex ($sp) { '^(a|auto)$' { 'auto' } '^(d|de)$' { 'de' } '^(e|en)$' { 'en' } default { $null } }
    if ($neueSprache) {
        $script:Cfg.Sprache = $(if ($neueSprache -eq 'auto') { $null } else { $neueSprache })
        $script:AktSprache = $(if ($neueSprache -eq 'auto') { Windows-Sprache } else { $neueSprache })   # gilt sofort, auch nach -Sprache
        $geaendert = $true
    }
    Write-Host ''
    Write-Host (T '5) Einmal am Tag beim Start nach einer neuen Version schauen') -ForegroundColor White
    $up = (Read-Host ((T 'Aktuell: {0}. J = ja, N = nein (Enter = unverändert)') -f $(if ($script:Cfg.UpdatePruefung) { T 'ja' } else { T 'nein' }))).Trim()
    if ($up -match '^(j|y)') { $script:Cfg.UpdatePruefung = $true; $geaendert = $true }
    elseif ($up -match '^n') { $script:Cfg.UpdatePruefung = $false; $script:Cfg.UpdateVerfuegbar = $null; $geaendert = $true }
    Write-Host ''
    Write-Host (T '6) Treiber: Sicherungsziel und Ausnahmen') -ForegroundColor White
    Write-Host (T 'Pakete auf der Ausnahmeliste werden nie gelöscht. Ausgenommene Laufwerke dürfen trotzdem Sicherungsziel sein.')
    $bz = Read-Host ((T 'Ordner für Treiber-Sicherungen [{0}] (- = Standard, Enter = unverändert)') -f $backupOrdner)
    if (-not [string]::IsNullOrWhiteSpace($bz)) {
        $script:Cfg.TreiberBackupOrdner = $(if ($bz.Trim() -eq '-') { $null } else { $bz.Trim().Trim('"') })
        $script:backupOrdner = $(if ($script:Cfg.TreiberBackupOrdner) { $script:Cfg.TreiberBackupOrdner } else { Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Wartung-Backups' })
        $geaendert = $true
    }
    foreach ($e in @(@('TreiberAusnahmeAnbieter', 'Anbieter (Teil des Namens, z. B. Samsung)'),
                     @('TreiberAusnahmePakete', 'Original-INF-Namen (Platzhalter * erlaubt, z. B. ssudbus*.inf; keine oemNN.inf, die Nummern wechseln)'),
                     @('TreiberAusnahmeIds', 'Geräte-IDs (Teil, z. B. VID_04E8)'))) {
        $jetzt = @($script:Cfg[$e[0]])
        $w = Read-Host ((T '{0} [{1}] (Komma-Liste, - = leer, Enter = unverändert)') -f (T $e[1]), $(if ($jetzt.Count -gt 0) { $jetzt -join ', ' } else { T 'keine' }))
        if ([string]::IsNullOrWhiteSpace($w)) { continue }
        $script:Cfg[$e[0]] = @(if ($w.Trim() -ne '-') { $w -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique })
        $geaendert = $true
    }
    if ($geaendert) { if (Speichere-Cfg) { Gut (T 'Einstellungen gespeichert.') } else { Hinweis (T 'Einstellungen konnten nicht gespeichert werden.') } }
    Start-Sleep -Seconds 2
}

function Zeige-Menue {
    while ($true) {
        Clear-Host
        Zeige-Kopf
        if ($NurAnzeigen) { Hinweis (T 'Modus "Nur anzeigen": es wird nichts verändert.') }
        if ($env:SAFEBOOT_OPTION) { Hinweis ((T 'Windows läuft im abgesicherten Modus ({0}). Updates/winget gehen hier meist nicht.') -f $env:SAFEBOOT_OPTION) }
        Write-Host ''
        $i = 0
        foreach ($m in $script:Registry) { $i++; Write-Host ("[{0,2}]{1} {2,-28} {3}" -f $i, $(if ($m.Standard) { '*' } else { ' ' }), (T $m.Name), (T $m.Info)) }
        Write-Host ''
        Write-Host (T '[S] Standardlauf (* markiert)   [K] Komplett (alle außer Debloat und Neustart-Optionen)   [E] Einstellungen   [H] Hilfe   [0] Beenden')
        Write-Host (T '[U] Nach neuer Version von PC Maintenance suchen und aktualisieren')
        $eingabe = Read-Host (T 'Auswahl (z. B. 3,6,11 oder S)')
        if ($eingabe -match '^\s*0\s*$') { return @() }
        if ($eingabe -match '^\s*[eE]\s*$') { Bearbeite-Einstellungen; continue }
        if ($eingabe -match '^\s*[hH?]\s*$') { Zeige-Info; continue }
        if ($eingabe -match '^\s*[uU]\s*$') { Selbst-Update -Neustart; [void](Read-Host (T 'Enter = weiter')); continue }

        $tokens = foreach ($t in ($eingabe -split '[,;\s]+' | Where-Object { $_ })) {
            if ($t -match '^\d+$' -and [int]$t -ge 1 -and [int]$t -le $script:Registry.Count) { $script:Registry[[int]$t - 1].Id }
            elseif ($t -match '^[sS]$') { 'Standard' }
            elseif ($t -match '^[kK]$') { 'Komplett' }
            else { $t }
        }
        $ids = Loese-Auswahl $tokens
        if ($ids.Count -gt 0) { return $ids }
        Hinweis (T 'Keine gültige Auswahl.')
        Start-Sleep -Seconds 2
    }
}

function Starte-Auswahl($ids) {
    $script:Zaehler = @{ Entfernt = 0; Behalten = 0; Geister = 0; InBenutzung = 0; Geschuetzt = 0 }
    $script:Ergebnis = @()
    $auswahl = @($script:Registry | Where-Object { (@($ids) -contains $_.Id) -and -not ($_.Interaktiv -and $Unbeaufsichtigt) })
    $nr = 0
    foreach ($m in $auswahl) {
        $nr++
        Schritt ((T '[{0}/{1}] {2}') -f $nr, $auswahl.Count, (T $m.Name))
        $vorher = $script:Hinweise
        $uhr = [Diagnostics.Stopwatch]::StartNew()
        $status = 'OK'
        try { & $m.Funktion } catch { $status = 'Fehler'; Hinweis ((T '{0} fehlgeschlagen: {1}') -f (T $m.Name), $_.Exception.Message) }
        $anz = $script:Hinweise - $vorher
        if ($status -eq 'OK' -and $anz -gt 0) { $status = 'Hinweise' }
        $script:Ergebnis += [pscustomobject]@{ Id = $m.Id; Modul = (T $m.Name); Status = $status; Hinweise = $anz; Dauer = $uhr.Elapsed.ToString('hh\:mm\:ss') }
    }
    $script:VerlaufVorher = $null; $script:VerlaufJetzt = $null
    if ($auswahl.Count -gt 0) {
        $script:VerlaufVorher = @(Lade-Verlauf | Where-Object { $_.Computer -eq $env:COMPUTERNAME }) | Select-Object -Last 1
        $script:VerlaufJetzt = Neuer-Verlaufseintrag (@($auswahl.Id) -join ',') ([int]($script:Ergebnis | Measure-Object Hinweise -Sum).Sum) @($script:Ergebnis | Where-Object { $_.Status -eq 'Fehler' }).Count
        if (-not $NurAnzeigen) { Speichere-Verlauf $script:VerlaufJetzt }
    }
    if (-not $NurAnzeigen -and $auswahl.Count -gt 0) {
        $script:Cfg.Letzter = (Get-Date).ToString('yyyy-MM-dd HH:mm')
        $script:Cfg.Module = @($ids) -join ','
        [void](Speichere-Cfg)
    }
}

function Zeige-Zusammenfassung {
    Schritt (T 'Zusammenfassung')
    Tabelle $script:Ergebnis @(
        @{ n = (T 'Modul'); e = { $_.Modul } }, @{ n = (T 'Status'); e = { T $_.Status } },
        @{ n = (T 'Hinweise'); e = { $_.Hinweise } }, @{ n = (T 'Dauer'); e = { $_.Dauer } })
    if ($script:Ergebnis | Where-Object { $_.Id -eq 'Treiber' }) {
        Info ((T 'Treiberpakete entfernt:            {0}') -f $script:Zaehler.Entfernt)
        Info ((T 'Löschen von Windows abgelehnt:     {0}') -f $script:Zaehler.Behalten)
        Info ((T 'Pakete von Geräten benutzt:        {0}') -f $script:Zaehler.InBenutzung)
        Info ((T 'Pakete geschützt (Extension, Microsoft, Drucker, Ausnahme, neueste): {0}') -f $script:Zaehler.Geschuetzt)
        if ($script:Zaehler.Geister -gt 0) { Info ((T 'Geister-Einträge entfernt:         {0}') -f $script:Zaehler.Geister) }
    }
    if ($script:Ergebnis | Where-Object { $_.Status -eq 'Fehler' }) { Hinweis (T 'Mindestens ein Modul ist fehlgeschlagen (Details im Protokoll).') }
    Zeige-Vergleich
    if ($logDatei) { Info ((T 'Protokoll: {0}') -f $logDatei) }

    $neustartNoetig = $script:NeustartEmpfohlen -or
        (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or
        (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
    if ($neustartNoetig -and -not $NurAnzeigen) {
        Hinweis (T 'Ein Neustart ist nötig, um die Änderungen abzuschließen.')
        if (JaNein (T 'Jetzt neu starten?')) { Neustart-Jetzt }
    } else { Gut (T 'Kein Neustart erforderlich.') }
}

# ---------------------------------------------------------------
# 6. Geplante Aufgabe + Desktop-Verknüpfung (einmalig)
# ---------------------------------------------------------------
if ($AufgabeEinrichten) {
    Schritt (T 'Geplante Aufgabe und Verknüpfung einrichten')
    $aufgabenName = 'Wartung-Treiber-Updates'
    try {
        $modulArg = if ($Module) { " -Module `"$($Module -join ',')`"" } else { '' }
        $aktion = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Unbeaufsichtigt$modulArg"
        $aufgabe = @{
            TaskName = $aufgabenName; Action = $aktion; Force = $true
            Principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Highest
            Settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 3)
        }
        if ($MitZeitplan) { $aufgabe.Trigger = New-ScheduledTaskTrigger -Weekly -WeeksInterval 4 -DaysOfWeek Sunday -At 12:00 }
        Register-ScheduledTask @aufgabe | Out-Null
        if ($MitZeitplan) { Gut ((T "Aufgabe '{0}' angelegt: startet per Klick UND automatisch alle 4 Wochen (sonntags 12:00).") -f $aufgabenName) }
        else { Gut ((T "Aufgabe '{0}' angelegt: startet nur, wenn du die Verknüpfung anklickst.") -f $aufgabenName) }

        $lnkName = T 'PC Maintenance starten'
        $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) "$lnkName.lnk"))
        $lnk.TargetPath = "$env:SystemRoot\System32\schtasks.exe"
        $lnk.Arguments = "/run /tn `"$aufgabenName`""
        $lnk.Save()
        Gut ((T 'Desktop-Verknüpfung "{0}" erstellt (startet ohne UAC-Abfrage).') -f $lnkName)
    } catch { Hinweis ((T 'Einrichtung fehlgeschlagen: {0}') -f $_.Exception.Message) }
    try { Stop-Transcript | Out-Null } catch { }
    Read-Host (T 'Fertig. Zum Schließen Enter drücken')
    exit
}

# ---------------------------------------------------------------
# Fernabfrage (-ComputerName) und direkter Neustart-Modus (-Startmodus), jeweils ohne Menü
# ---------------------------------------------------------------
if ($SelbstUpdate) {
    Selbst-Update
    try { Stop-Transcript | Out-Null } catch { }
    if (-not $Unbeaufsichtigt) { Read-Host (T 'Fertig. Zum Schließen Enter drücken') }
    exit
}

if ($ComputerName) {
    Schritt (T 'Fernabfrage (nur lesend)')
    foreach ($pc in $ComputerName) {
        Unter $pc
        try { $s = Hole-Status $pc; Zeige-Status $s; Gut ((T 'Bericht: {0}.html') -f (Schreibe-Bericht $s)) }
        catch { Hinweis ((T '{0} nicht erreichbar oder Remoting aus: {1}') -f $pc, $_.Exception.Message) }
    }
    try { Stop-Transcript | Out-Null } catch { }
    if (-not $Unbeaufsichtigt) { Read-Host (T 'Fertig. Zum Schließen Enter drücken') }
    exit
}

if ($Startmodus) {
    if ($Unbeaufsichtigt) { Hinweis (T 'Neustart-Optionen sind nur interaktiv verfügbar.') }
    else { Fuehre-Startmodus $Startmodus }
    try { Stop-Transcript | Out-Null } catch { }
    if (-not $Unbeaufsichtigt) { Read-Host (T 'Fertig. Zum Schließen Enter drücken') }
    exit
}

# ---------------------------------------------------------------
# 7. Start
# ---------------------------------------------------------------
if ($Module -or $Unbeaufsichtigt) {
    $ids = Loese-Auswahl $(if ($Module) { $Module } else { 'Standard' })
    Write-Host ''
    Zeige-Kopf
    if ($NurAnzeigen) { Hinweis (T 'Modus "Nur anzeigen": es wird nichts verändert.') }
    Starte-Auswahl $ids
    Zeige-Zusammenfassung
    try { Stop-Transcript | Out-Null } catch { }
    Write-Host ''
    if ($Unbeaufsichtigt) { Start-Sleep -Seconds 15 } else { Read-Host (T 'Fertig. Zum Schließen Enter drücken') }
    if ($script:Ergebnis | Where-Object { $_.Status -eq 'Fehler' }) { exit 1 }   # Exitcode 1 = mindestens ein Modul fehlgeschlagen
} else {
    if (-not $script:Cfg.InfoGezeigt) {   # Info-Seite beim ersten Start
        Zeige-Info
        $script:Cfg.InfoGezeigt = $true
        [void](Speichere-Cfg)
    }
    Pruefe-UpdateStill
    while ($true) {
        $ids = Zeige-Menue
        if ($ids.Count -eq 0) { break }
        Starte-Auswahl $ids
        Zeige-Zusammenfassung
        Read-Host (T 'Enter für zurück zum Menü')
    }
    try { Stop-Transcript | Out-Null } catch { }
}

# Kompatibilität: Das Selbst-Update der Versionen 2026-12-17.2 bis .4 erwartet am Dateiende einen geprüften Block.
# Er enthält nur diesen Hinweistext; das eigentliche Win11Debloat wird bei Bedarf geladen (Hole-DebloatPaket).
###DEBLOAT-PAKET Hinweis sha256=5fae00fb836b6996d82e95c04269f6a13abb348f4de78a8d0c0d9b11832a794f
#UEMgTWFpbnRlbmFuY2U6IFdpbjExRGVibG9hdCB3aXJkIHNlaXQgVmVyc2lvbiAyMDI2LTEyLTE3LjUgYmVpIEJlZGFyZiB2b24gR2l0SHViIGdlbGFkZW4u
