<#
.SYNOPSIS
    PC Maintenance: modular Windows maintenance with a menu, in English or German. Without parameters the menu appears; -Module or -Unbeaufsichtigt run without it.
    PC Maintenance: modulare Windows-Wartung mit Menü, auf Englisch oder Deutsch. Ohne Parameter erscheint das Menü, mit -Module oder -Unbeaufsichtigt läuft es ohne.

.DESCRIPTION
    Module (* = Standardlauf):
      Restore*  TreiberBackup  Treiber*  TreiberUpdate*  TreiberInventur  Problemgeraete  WinUpdate  WUReparatur  Winget*  Office*  Defender  Sicherheit*
      Aufraeumen  Browser  Archiv  Warnungen*  Export  Supportpaket  Integritaet  Laufwerke  GrosseOrdner  Netzwerk  Bericht
      Autostart  Inventar  Akku  Speichertest  Debloat  Startoptionen  DebloatStatus
      (WUReparatur, Problemgeraete, Speichertest, Debloat und Startoptionen nur interaktiv)
    Verlauf: Jeder Lauf (außer -NurAnzeigen) speichert freien Platz und Hinweise in Dokumente\Wartung-Logs\verlauf.json;
    die Zusammenfassung vergleicht mit dem letzten Lauf, der HTML-Bericht zeigt die letzten 10 Läufe.
    Sprache: richtet sich nach der Windows-Anzeigesprache (Deutsch -> Deutsch, sonst Englisch). Ändern im Menü unter [E]
    oder mit -Sprache de / -Sprache en. Beim ersten Start im Menü erscheint eine Info-Seite, später jederzeit unter [H].
    Texte: Im Code steht der deutsche Text in T '...'; die englische Fassung steht in der Tabelle $enPaare (Abschnitt 0).
    Debloat = Win11Debloat (MIT-Lizenz, github.com/Raphire/Win11Debloat, Version 2026.12.28-r2). Das Paket steckt als
    Base64-Kommentar am Dateiende (offizielles Release-ZIP; entfernt: Sprachdateien außer Deutsch/Englisch, README,
    Run.bat, Get.ps1). Bei Bedarf wird es per SHA-256 geprüft, in einen Temp-Ordner entpackt und danach gelöscht.
    Die gewählte Sprache wird an das Win11Debloat-Fenster weitergegeben (dessen Konsolenmenü ist immer Englisch).
    Die Datei nur als UTF-8 mit BOM speichern.
    DebloatStatus liest nur (Registry und installierte Apps) und läuft auch unbeaufsichtigt.
    Komplett schließt Debloat und Startoptionen aus. Win11Debloat legt seine Sicherungen unter %LOCALAPPDATA%\Win11Debloat ab.
    Wichtig: Alles unterhalb der Paketkopfzeile am Dateiende nicht verändern oder löschen.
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
$script:Version = '2027-01-01.2'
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
    'Eingebettetes Win11Debloat-Paket fehlt.', 'Embedded Win11Debloat package missing.'
    'Eingebettetes Win11Debloat-Paket ist beschädigt.', 'Embedded Win11Debloat package is damaged.'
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
    'DNS leeren, Test, Brücken-Prüfung, optional Reset', 'Flush DNS, test, bridge check, optional reset'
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
    'Datenschutz-Check', 'Privacy check'
    'Telemetrie, Werbung, KI, Werbe-Apps: was ist aus? (nur Anzeige)', 'Telemetry, ads, AI, bloat apps: what is off? (display only)'
    'Datenschutz, Werbung und KI (laut Registry)', 'Privacy, ads and AI (according to the registry)'
    '[x] = so eingestellt, wie Win11Debloat es einstellt (egal ob durch Win11Debloat oder von Hand). Insgesamt {0} von {1} prüfbaren Einstellungen.', '[x] = set the way Win11Debloat sets it (whether by Win11Debloat or by hand). In total {0} of {1} checkable settings.'
    'Vorinstallierte Apps', 'Preinstalled apps'
    'App-Liste nicht abfragbar.', 'App list cannot be read.'
    'Keine der {0} Apps installiert, die Win11Debloat standardmäßig entfernt.', 'None of the {0} apps that Win11Debloat removes by default is installed.'
    '{0} von {1} Apps installiert, die Win11Debloat standardmäßig entfernt:', '{0} of {1} apps installed that Win11Debloat removes by default:'
    'Ändern oder zurücknehmen: Modul "Windows entrümpeln" (nur im Menü). Große Windows-Updates bringen Apps und Werbung oft zurück.', 'Change or undo: module "Debloat Windows" (menu only). Big Windows updates often bring apps and ads back.'
    'Telemetrie-Aufgaben in der Aufgabenplanung wieder eingeschaltet: {0}', 'Telemetry tasks in Task Scheduler switched on again: {0}'
    'Keine Einstellung gefunden, die sich hier zurücknehmen lässt.', 'No setting found that can be undone here.'
    'Diese Einstellungen sind zurzeit so gesetzt, wie Win11Debloat sie setzt (egal ob durch Win11Debloat oder von Hand):', 'These settings are currently set the way Win11Debloat sets them (whether by Win11Debloat or by hand):'
    'Welche zurücknehmen? Nummern (z. B. 1,3-5), A = alle, Enter = keine', 'Which to undo? Numbers (e.g. 1,3-5), A = all, Enter = none'
    'Nichts ausgewählt, nichts geändert.', 'Nothing selected, nothing changed.'
    '{0} Einstellung(en) zurücknehmen? Vorher wird ein Wiederherstellungspunkt versucht.', 'Undo {0} setting(s)? A restore point is attempted first.'
    'Nicht zurückgenommen: {0} (reg.exe meldet Code {1}).', 'Not undone: {0} (reg.exe reports code {1}).'
    'Zurückgenommen: {0}', 'Undone: {0}'
    'Manche Änderungen wirken erst nach Abmelden oder Neustart. Entfernte Apps kommen dadurch nicht zurück, bei Bedarf aus dem Microsoft Store installieren.', 'Some changes only take effect after signing out or restarting. Removed apps do not come back this way; install them from the Microsoft Store if needed.'
    '  [5] Gaming-Profil            Datenschutz, Werbung und KI aus; Xbox, Game Bar, Store und Treiber bleiben', '  [5] Gaming profile           privacy, ads and AI off; Xbox, Game Bar, Store and drivers stay'
    '  [6] Letzte Auswahl          zuletzt in Win11Debloat gewählte Einstellungen erneut anwenden (Stand {0})', '  [6] Last selection          apply the settings last chosen in Win11Debloat again (saved {0})'
    '  [6] Letzte Auswahl          (noch keine gespeichert: einmal [1] oder [2] benutzen)', '  [6] Last selection          (none saved yet: use [1] or [2] once)'
    '  [7] Status anzeigen          was ist schon abgeschaltet, welche Werbe-Apps sind da (ändert nichts)', '  [7] Show status             what is already off, which bloat apps are there (changes nothing)'
    '  [8] Zurücknehmen             einzelne Einstellungen wieder auf Windows-Standard setzen', '  [8] Undo                    set single settings back to the Windows default'
    'Gaming-Profil: aus gehen Telemetrie, Tipps und Werbung (Windows, Sperrbildschirm, Einstellungen, Edge), Bing- und Store-Vorschläge in der Suche, Copilot, Recall, Click to Do, der KI-Dienst, KI in Edge und der Edge-Schnellstart. Xbox, Game Bar, Microsoft Store, Treiber-Updates und Hintergrund-Apps bleiben, wie sie sind.', 'Gaming profile: switches off telemetry, tips and ads (Windows, lock screen, Settings, Edge), Bing and Store suggestions in search, Copilot, Recall, Click to Do, the AI service, AI in Edge and Edge startup boost. Xbox, Game Bar, Microsoft Store, driver updates and background apps stay as they are.'
    'Jetzt ohne weitere Rückfrage anwenden?', 'Apply now without further questions?'
    'Einstellung', 'Setting'
    'umgesetzt', 'applied'
    'nicht umgesetzt', 'not applied'
    'nicht prüfbar', 'cannot be checked'
    'Freier Platz auf {0}: {1} MB weniger als vorher (Windows legt in der Zwischenzeit z. B. Updates ab).', 'Free space on {0}: {1} MB less than before (Windows stores e.g. updates in the meantime).'
    '{0} benutzte Treiberpakete sind älter als 3 Jahre (das ist oft in Ordnung, z. B. bei Chipsatz-Treibern):', '{0} driver packages in use are older than 3 years (often fine, e.g. for chipset drivers):'
    'Anzahl', 'Count'
    'Archiv-Pflege: {0} unfertige oder beschädigte Treiber-Sicherung(en) entfernt (z. B. nach einem Abbruch).', 'Archive cleanup: removed {0} unfinished or damaged driver backup(s) (e.g. after an interruption).'
    'Neuer Versuch für {0} abgelehnte Pakete, nachdem die Geister-Einträge entfernt sind:', 'Trying {0} refused packages again now that the ghost entries are removed:'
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
    # Netzwerkbrücke und feste IP (2026-12-31.3)
    'Netzwerkbrücke', 'Network bridge'
    '{0}: RSC und LSO sind aus.', '{0}: RSC and LSO are off.'
    '{0}: RSC und LSO werden nicht unterstützt.', '{0}: RSC and LSO are not supported.'
    '{0} ist aktiv, aber kein Mitglied der Brücke wurde erkannt. RSC/LSO wurde nicht geprüft (Ausgabe von "netsh bridge show adapter" prüfen).', '{0} is active, but no bridge member was detected. RSC/LSO was not checked (check the output of "netsh bridge show adapter").'
    '{0}: RSC oder LSO ist an. Zusammen mit einer Netzwerkbrücke kann das den Download stark bremsen.', '{0}: RSC or LSO is on. Together with a network bridge this can slow downloads down a lot.'
    'RSC und LSO für {0} ausschalten? (Verbindung kann kurz abbrechen)', 'Turn off RSC and LSO for {0}? (connection may drop briefly)'
    '{0}: RSC und LSO ausgeschaltet. Zurück: Enable-NetAdapterRsc bzw. Enable-NetAdapterLso -Name "{0}"', '{0}: RSC and LSO turned off. To undo: Enable-NetAdapterRsc and Enable-NetAdapterLso -Name "{0}"'
    '{0}: RSC oder LSO ließ sich nicht ausschalten.', '{0}: RSC or LSO could not be turned off.'
    'Feste IP-Adresse eingetragen: {0}.', 'Static IP address set: {0}.'
    'Das Zurücksetzen löscht wahrscheinlich die feste IP auf {0} und fest eingetragene DNS-Server. Danach muss beides neu eingetragen werden.', 'The reset will probably delete the static IP on {0} and manually set DNS servers. Both will have to be entered again afterwards.'
    'Wirklich zurücksetzen?', 'Really reset?'
    'Das Zurücksetzen löscht wahrscheinlich die feste IP auf {0} und fest eingetragene DNS-Server und entfernt die Netzwerkbrücke ({1}). Danach müssen IP und DNS neu eingetragen und die Brücke neu eingerichtet werden.', 'The reset will probably delete the static IP on {0} and manually set DNS servers, and remove the network bridge ({1}). Afterwards IP and DNS have to be entered again and the bridge set up again.'
    'Das Zurücksetzen entfernt wahrscheinlich die Netzwerkbrücke ({0}). Danach muss sie neu eingerichtet werden.', 'The reset will probably remove the network bridge ({0}). It will have to be set up again afterwards.'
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
    'Die Skriptdatei ist nicht lesbar, das Paket kann nicht entpackt werden.', 'The script file is not readable; the package cannot be extracted.'
    'Eingebettetes Win11Debloat-Paket nicht gefunden (wurde das Dateiende gekürzt?).', 'Embedded Win11Debloat package not found (was the end of the file cut off?).'
    'Die Paketkopfzeile ist beschädigt.', 'The package header line is damaged.'
    'Die Prüfsumme des eingebetteten Pakets stimmt nicht (Datei beschädigt).', 'The checksum of the embedded package does not match (file damaged).'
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
    'Entpacke das eingebettete Win11Debloat-Paket ...', 'Extracting the embedded Win11Debloat package ...'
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
            '    Chocolatey, Scoop), Office, Defender, security and privacy check, cleanup, browser cache, drives, largest folders,'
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
            '    Chocolatey, Scoop), Office, Defender, Sicherheits- und Datenschutz-Check, Aufräumen, Browser-Cache, Laufwerke, größte Ordner,'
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
# Unfertige Sicherungen (Abbruch beim Export oder Packen) tragen "_unfertig" im Namen und zählen nie.
# Eine ZIP zählt nur, wenn sie sich öffnen lässt und .inf-Dateien enthält (abgebrochene ZIPs lassen sich nicht öffnen).
function Ist-GueltigeSicherung($b) {
    if ($b.Name -like '*_unfertig*') { return $false }
    if ($b.PSIsContainer) { return [bool](Get-ChildItem -LiteralPath $b.FullName -Recurse -File -Filter '*.inf' -ErrorAction SilentlyContinue | Select-Object -First 1) }
    if ($b.Extension -ne '.zip' -or $b.Length -le 0) { return $false }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $z = [IO.Compression.ZipFile]::OpenRead($b.FullName)
        try { return [bool]($z.Entries | Where-Object { $_.Name -like '*.inf' } | Select-Object -First 1) } finally { $z.Dispose() }
    } catch { return $false }
}
function Ordner-Groesse($pfad) {
    try { return [long](Get-ChildItem -LiteralPath $pfad -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum } catch { return [long]0 }
}
# Löscht alte Logs und alte Treiber-Sicherungen nach den Aufbewahrungs-Einstellungen.
# Logs: mindestens die 3 neuesten bleiben. Sicherungen: die neueste bleibt immer, der Rest nur bis max. Anzahl und Alter.
function Pflege-Archive([switch]$Still) {
    $frei = [long]0; $anzLogs = 0; $anzBackups = 0; $anzReste = 0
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
        foreach ($b in @($alle | Where-Object { -not (Ist-GueltigeSicherung $_) })) {   # Reste abgebrochener oder beschädigter Sicherungen
            $frei += $(if ($b.PSIsContainer) { Ordner-Groesse $b.FullName } else { $b.Length })
            Remove-Item -LiteralPath $b.FullName -Recurse -Force -ErrorAction SilentlyContinue
            $anzReste++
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
    if ($anzReste -gt 0) { Info ((T 'Archiv-Pflege: {0} unfertige oder beschädigte Treiber-Sicherung(en) entfernt (z. B. nach einem Abbruch).') -f $anzReste) }
    if ($anzLogs + $anzBackups -gt 0) {
        Info ((T 'Archiv-Pflege: {0} alte Logs und {1} alte Treiber-Sicherungen gelöscht ({2:N1} MB frei).') -f $anzLogs, $anzBackups, ($frei / 1MB))
    } elseif ($anzReste -eq 0 -and -not $Still) { Info (T 'Archiv-Pflege: nichts Altes zu löschen.') }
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
            if ($z) { if ($z.Temperature -gt 0) { $temp = $z.Temperature }; $wear = $z.Wear }   # 0 °C = Sensor liefert nichts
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
            @{ n = (T 'Temp. °C'); e = { if ($null -eq $_.TempC) { '-' } else { $_.TempC } } }, @{ n = (T 'Verschleiß %'); e = { $_.VerschleissProzent } })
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
    $sich = @(); $verlauf = @(); $deb = $null
    if ($s.Computer -eq $env:COMPUTERNAME) {   # nur für diesen PC: Sicherheits-Check und Verlauf ergänzen
        $sich = @(Hole-Sicherheit)
        $verlauf = @(Lade-Verlauf | Where-Object { $_.Computer -eq $s.Computer } | Select-Object -Last 10)
        $s | Add-Member -NotePropertyName Sicherheit -NotePropertyValue $sich -Force
        $s | Add-Member -NotePropertyName Verlauf -NotePropertyValue $verlauf -Force
        try {   # Datenschutz-Check: aus diesem Lauf, sonst frisch gelesen
            if (-not $script:DebloatStatus) { $script:DebloatStatus = Mit-DebloatPaket { param($o) Lese-DebloatStatus $o } }
            $deb = [pscustomobject]@{ Einstellungen = @($script:DebloatStatus.Einstellungen | Where-Object Wichtig | Select-Object Id, Name, Umgesetzt)
                                      AppsStandard = $script:DebloatStatus.AppsStandard; AppsInstalliert = $script:DebloatStatus.AppsInstalliert }
            $s | Add-Member -NotePropertyName Datenschutz -NotePropertyValue $deb -Force
        } catch { $deb = $null }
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
    foreach ($d in @($s.Platten)) { [void]$h.AppendLine("<tr><td>$(& $e $d.Name)</td><td>$(& $e $d.Typ)</td><td>$(& $e $d.Zustand)</td><td>$(if ($null -eq $d.TempC) { '-' } else { & $e $d.TempC })</td><td>$(& $e $d.VerschleissProzent)</td></tr>") }
    [void]$h.AppendLine('</table>')
    if ($sich.Count -gt 0) {
        $klasse = @{ Gruen = 'ok'; Gelb = 'g'; Rot = 'w'; Grau = 'grau' }
        [void]$h.AppendLine("<h2>$(& $e (T 'Sicherheit'))</h2><table><tr><th>$(& $e (T 'Bereich'))</th><th>$(& $e (T 'Status'))</th><th>$(& $e (T 'Detail'))</th></tr>")
        foreach ($z in $sich) { [void]$h.AppendLine("<tr><td>$(& $e $z.Bereich)</td><td class='$($klasse[$z.Ampel])'>$(& $e (Ampel-Wort $z.Ampel))</td><td>$(& $e $z.Detail)</td></tr>") }
        [void]$h.AppendLine('</table>')
    }
    if ($deb) {
        [void]$h.AppendLine("<h2>$(& $e (T 'Datenschutz, Werbung und KI (laut Registry)'))</h2><table><tr><th>$(& $e (T 'Einstellung'))</th><th>$(& $e (T 'Status'))</th></tr>")
        foreach ($z in @($deb.Einstellungen)) {
            $wort, $kl = $(if ($z.Umgesetzt -eq $true) { (T 'umgesetzt'), 'ok' } elseif ($z.Umgesetzt -eq $false) { (T 'nicht umgesetzt'), 'grau' } else { (T 'nicht prüfbar'), 'grau' })
            [void]$h.AppendLine("<tr><td>$(& $e $z.Name)</td><td class='$kl'>$(& $e $wort)</td></tr>")
        }
        [void]$h.AppendLine('</table>')
        if ($null -ne $deb.AppsInstalliert) { [void]$h.AppendLine("<p>$(& $e ((T '{0} von {1} Apps installiert, die Win11Debloat standardmäßig entfernt:') -f @($deb.AppsInstalliert).Count, $deb.AppsStandard)) $(& $e ((@($deb.AppsInstalliert) | Sort-Object) -join ', '))</p>") }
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
    @('Netzwerk',      'Netzwerk',                 'DNS leeren, Test, Brücken-Prüfung, optional Reset', $false),
    @('Bericht',       'Systembericht',            'Uptime, RAM, Autostart, Fehler, Abstürze',     $false),
    @('Autostart',     'Autostart prüfen',         'Fehlende Dateien und Signaturen',              $false),
    @('Inventar',      'Hardware-Inventar',        'Board, BIOS, CPU, RAM-Riegel, GPU, TPM',       $false),
    @('Akku',          'Akku-Bericht',             'Akku-Zustand und Windows-Akkubericht (Laptops)', $false),
    @('Speichertest',  'Speichertest',             'Arbeitsspeicher mit Windows-Speicherdiagnose prüfen', $false, $true),
    @('Debloat',       'Windows entrümpeln',       'Win11Debloat: Apps, Telemetrie, Werbung',      $false, $true),
    @('Startoptionen', 'Neustart-Optionen',        'Safe Mode, UEFI/BIOS, anderes System', $false, $true),
    @('DebloatStatus', 'Datenschutz-Check',        'Telemetrie, Werbung, KI, Werbe-Apps: was ist aus? (nur Anzeige)', $false)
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
    $roh = $ziel + '_unfertig'   # erst nach vollständigem Export umbenannt; ein Abbruch hinterlässt nur "_unfertig"
    try {   # misslingt der Export, wird der Rest gelöscht und der Fehler weitergegeben (dann löscht Modul-Treiber nichts)
        New-Item -ItemType Directory -Path $roh -Force -ErrorAction Stop | Out-Null
        Info ((T 'Exportiere nach {0} ...') -f $ziel)
        Export-WindowsDriver -Online -Destination $roh -ErrorAction Stop | Out-Null
        $dateien = @(Get-ChildItem $roh -Recurse -File)
        if (-not ($dateien | Where-Object { $_.Extension -eq '.inf' })) { throw (T 'Treiber-Export ist leer.') }
        Rename-Item -LiteralPath $roh -NewName (Split-Path $ziel -Leaf) -ErrorAction Stop
    } catch {
        Remove-Item -LiteralPath $roh -Recurse -Force -ErrorAction SilentlyContinue
        throw
    }
    $mbRoh = ($dateien | Measure-Object Length -Sum).Sum / 1MB
    $zip = "$ziel.zip"
    $zipRoh = $ziel + '_unfertig.zip'   # erst nach erfolgreichem Packen umbenannt
    try {   # als ZIP packen spart Platz (der Ordner wird danach gelöscht); bei Fehler bleibt der Ordner
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::CreateFromDirectory($ziel, $zipRoh, [IO.Compression.CompressionLevel]::Optimal, $false)
        if ((Get-Item -LiteralPath $zipRoh).Length -le 0) { throw (T 'ZIP ist leer.') }
        Rename-Item -LiteralPath $zipRoh -NewName (Split-Path $zip -Leaf) -ErrorAction Stop
        Remove-Item -LiteralPath $ziel -Recurse -Force
        $ziel = $zip
        Gut ((T 'Treiber gesichert: {0:N1} MB als ZIP {1:N1} MB. Wiederherstellen: ZIP entpacken, dann pnputil /add-driver *.inf /subdirs /install') -f $mbRoh, ((Get-Item -LiteralPath $zip).Length / 1MB))
    } catch {
        Remove-Item -LiteralPath $zipRoh -Force -ErrorAction SilentlyContinue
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

function Ist-Version($v) { try { [void][version]"$v"; return $true } catch { return $false } }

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
    $script:TreiberAbgelehnt = @()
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
        else { Info ((T '{0} bleibt erhalten (noch in Benutzung oder nicht löschbar, Code {1}).') -f $x.Paket, $code); $script:Zaehler.Behalten++; $script:TreiberAbgelehnt += $x }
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
    $grenze = (Get-Date).AddYears(-3)
    $geraeteCim = @()
    try { $geraeteCim = @(Get-CimInstance Win32_PnPSignedDriver -ErrorAction Stop | Where-Object { "$($_.InfName)" -match '^oem\d+\.inf$' }) } catch { }
    $alt = @($geraeteCim | Where-Object { $_.DeviceName -and (Treiber-Datum $_.DriverDate) -and (Treiber-Datum $_.DriverDate) -lt $grenze } |
             Group-Object InfName | ForEach-Object {   # ein Eintrag je Paket, auch wenn es mehrere Geräte benutzen
                 $g = $_.Group[0]
                 [pscustomobject]@{ Name = (@($_.Group | ForEach-Object DeviceName | Select-Object -Unique) -join ', '); Anzahl = $_.Count
                                    Anbieter = $g.DriverProviderName; Version = $g.DriverVersion; Datum = (Treiber-Datum $g.DriverDate); Paket = $_.Name }
             } | Sort-Object Datum | Select-Object -First 15)
    if ($alt.Count -eq 0) { Gut (T 'Keine. Alle benutzten Drittanbieter-Treiber sind jünger als 3 Jahre.') }
    else {
        Info ((T '{0} benutzte Treiberpakete sind älter als 3 Jahre (das ist oft in Ordnung, z. B. bei Chipsatz-Treibern):') -f $alt.Count)
        Tabelle $alt @(
            @{ n = (T 'Gerät'); e = { $_.Name } }, @{ n = (T 'Anzahl'); e = { $_.Anzahl } }, @{ n = (T 'Anbieter'); e = { $_.Anbieter } },
            @{ n = 'Version'; e = { $_.Version } }, @{ n = (T 'Datum'); e = { $_.Datum.ToString('yyyy-MM-dd') } }, @{ n = (T 'Paket'); e = { $_.Paket } })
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
    $abgelehnt = @()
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
            $abgelehnt = @($script:TreiberAbgelehnt | Where-Object { $frage -contains $_ })   # Windows lehnt ab, solange Geister-Einträge auf das Paket zeigen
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
        elseif ($GeisterEntfernen -or (-not $Unbeaufsichtigt -and (JaNein (T 'Diese Einträge entfernen (Liste wird vorher als CSV gesichert)?')))) {
            Entferne-Geister $geister
            if ($abgelehnt.Count -gt 0 -and $script:Zaehler.Geister -gt 0) {
                Info ((T 'Neuer Versuch für {0} abgelehnte Pakete, nachdem die Geister-Einträge entfernt sind:') -f $abgelehnt.Count)
                $script:Zaehler.Behalten -= $abgelehnt.Count
                if ((Entferne-Treiberpakete $abgelehnt) -gt 0) { $script:NeustartEmpfohlen = $true }
            }
        }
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
    $diff = [math]::Round(((Get-PSDrive -Name $lw).Free - $frei0) / 1MB, 1)
    if ($diff -ge 0) { Gut ((T 'Freier Platz auf {0}: insgesamt {1} MB mehr.') -f $lw, $diff) }
    else { Info ((T 'Freier Platz auf {0}: {1} MB weniger als vorher (Windows legt in der Zwischenzeit z. B. Updates ab).') -f $lw, (-$diff)) }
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
            if ($z) {
                $temp = $(if ($z.Temperature -gt 0) { $z.Temperature } else { '-' })
                $werte = foreach ($v in $z.Wear, $z.PowerOnHours, $z.ReadErrorsTotal) { if ($null -eq $v -or "$v" -eq '') { '-' } else { $v } }
                Info ((T '{0}: {1} °C, Verschleiß {2}, Betriebsstunden {3}, Lesefehler {4}') -f $p.FriendlyName, $temp, $werte[0], $werte[1], $werte[2])
            }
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

# Adapter, die in einer Windows-Netzwerkbrücke stecken (Spalte IsBridged aus "netsh bridge show adapter")
function Get-BrueckenAdapter {
    $zeilen = @(& netsh.exe bridge show adapter 2>$null)
    foreach ($a in @(Get-NetAdapter -ErrorAction SilentlyContinue)) {
        if (-not $a.InterfaceGuid) { continue }
        foreach ($z in $zeilen) {
            if ("$z".IndexOf("$($a.InterfaceGuid)", [StringComparison]::OrdinalIgnoreCase) -ge 0 -and "$z" -match '\s(Yes|No|Ja|Nein)\s+(Yes|No|Ja|Nein)\s+\S+\s*$' -and $Matches[1] -in 'Yes', 'Ja') { $a; break }
        }
    }
}

# 'An' = RSC oder LSO ist an, 'Aus' = beides aus, 'NichtUnterstuetzt' = der Adapter kann weder RSC noch LSO
function Test-RscLso([string]$name) {
    $rsc = Get-NetAdapterRsc -Name $name -ErrorAction SilentlyContinue
    $lso = Get-NetAdapterLso -Name $name -ErrorAction SilentlyContinue
    if (-not $rsc -and -not $lso) { return 'NichtUnterstuetzt' }
    if ($rsc.IPv4Enabled -or $rsc.IPv6Enabled -or $lso.V1IPv4Enabled -or $lso.IPv4Enabled -or $lso.IPv6Enabled) { return 'An' }
    return 'Aus'
}

# RSC/LSO fassen Pakete zusammen. In einer Netzwerkbrücke kann das den Durchsatz stark drücken.
function Pruefe-Netzwerkbruecke {
    $script:BrueckeNamen = @()   # für die Warnung vor dem Reset: Mitglieder der Brücke oder der Brücken-Adapter selbst
    $adapter = @(Get-BrueckenAdapter)
    if ($adapter.Count -gt 0) { $script:BrueckeNamen = @($adapter | ForEach-Object { $_.Name }) }
    if ($adapter.Count -eq 0) {
        # Kein stiller Fehler: Brücken-Adapter aktiv, aber kein Mitglied erkannt (z. B. andere netsh-Ausgabe)
        $bruecke = @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' -and $_.InterfaceDescription -like '*Multiplexor*' })
        if ($bruecke.Count -gt 0) {
            $script:BrueckeNamen = @($bruecke | ForEach-Object { $_.Name })
            Unter (T 'Netzwerkbrücke')
            Hinweis ((T '{0} ist aktiv, aber kein Mitglied der Brücke wurde erkannt. RSC/LSO wurde nicht geprüft (Ausgabe von "netsh bridge show adapter" prüfen).') -f (($bruecke | ForEach-Object { $_.Name }) -join ', '))
        }
        return
    }
    Unter (T 'Netzwerkbrücke')
    foreach ($a in $adapter) {
        $zustand = Test-RscLso $a.Name
        if ($zustand -eq 'NichtUnterstuetzt') { Info ((T '{0}: RSC und LSO werden nicht unterstützt.') -f $a.Name); continue }
        if ($zustand -eq 'Aus') { Gut ((T '{0}: RSC und LSO sind aus.') -f $a.Name); continue }
        Hinweis ((T '{0}: RSC oder LSO ist an. Zusammen mit einer Netzwerkbrücke kann das den Download stark bremsen.') -f $a.Name)
        if ($NurAnzeigen -or -not (JaNein ((T 'RSC und LSO für {0} ausschalten? (Verbindung kann kurz abbrechen)') -f $a.Name))) { continue }
        Disable-NetAdapterRsc -Name $a.Name -Confirm:$false -ErrorAction SilentlyContinue
        Disable-NetAdapterLso -Name $a.Name -Confirm:$false -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 5
        if ((Test-RscLso $a.Name) -eq 'An') { Hinweis ((T '{0}: RSC oder LSO ließ sich nicht ausschalten.') -f $a.Name) }
        else { Gut ((T '{0}: RSC und LSO ausgeschaltet. Zurück: Enable-NetAdapterRsc bzw. Enable-NetAdapterLso -Name "{0}"') -f $a.Name) }
    }
}

function Modul-Netzwerk {
    Tabelle @(Get-NetAdapter -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Up' }) @('Name', 'InterfaceDescription', 'LinkSpeed')
    if (Test-Connection -ComputerName 1.1.1.1 -Count 2 -Quiet -ErrorAction SilentlyContinue) { Gut (T 'Internet erreichbar (1.1.1.1).') } else { Hinweis (T 'Keine Verbindung zu 1.1.1.1.') }
    try { Resolve-DnsName microsoft.com -ErrorAction Stop | Out-Null; Gut (T 'DNS-Auflösung funktioniert.') } catch { Hinweis (T 'DNS-Auflösung fehlgeschlagen.') }
    Pruefe-Netzwerkbruecke
    if ($NurAnzeigen) { return }
    & ipconfig.exe /flushdns | Out-Null
    Gut (T 'DNS-Cache geleert.')
    $fest = @()
    if (-not $Unbeaufsichtigt) {
        $fest = @(Get-NetIPAddress -AddressFamily IPv4 -PrefixOrigin Manual -ErrorAction SilentlyContinue | Where-Object { $_.InterfaceAlias -notlike 'vEthernet*' })
        # nur Info (zählt nicht als Hinweis); gewarnt wird erst, wenn wirklich zurückgesetzt werden soll
        if ($fest.Count -gt 0) { Info ((T 'Feste IP-Adresse eingetragen: {0}.') -f (($fest | ForEach-Object { "$($_.InterfaceAlias) $($_.IPAddress)/$($_.PrefixLength)" }) -join ', ')) }
    }
    if (JaNein (T 'Winsock und TCP/IP komplett zurücksetzen? (Neustart nötig)')) {
        $bruecke = @($script:BrueckeNamen)
        if ($fest.Count -gt 0 -or $bruecke.Count -gt 0) {
            $ipText = (@($fest | ForEach-Object { $_.InterfaceAlias }) | Select-Object -Unique) -join ', '
            $brText = $bruecke -join ', '
            if ($fest.Count -gt 0 -and $bruecke.Count -gt 0) {
                Hinweis ((T 'Das Zurücksetzen löscht wahrscheinlich die feste IP auf {0} und fest eingetragene DNS-Server und entfernt die Netzwerkbrücke ({1}). Danach müssen IP und DNS neu eingetragen und die Brücke neu eingerichtet werden.') -f $ipText, $brText)
            } elseif ($fest.Count -gt 0) {
                Hinweis ((T 'Das Zurücksetzen löscht wahrscheinlich die feste IP auf {0} und fest eingetragene DNS-Server. Danach muss beides neu eingetragen werden.') -f $ipText)
            } else {
                Hinweis ((T 'Das Zurücksetzen entfernt wahrscheinlich die Netzwerkbrücke ({0}). Danach muss sie neu eingerichtet werden.') -f $brText)
            }
            if (-not (JaNein (T 'Wirklich zurücksetzen?'))) { Info (T 'Nicht zurückgesetzt.'); return }
        }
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
    $autostart = @(Hole-Autostart)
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
# Autostart-Einträge ohne Doppelte: Windows liefert HKU\.DEFAULT und HKU\S-1-5-18 (derselbe Bereich) getrennt
function Hole-Autostart {
    $gesehen = @{}
    return @(Get-CimInstance Win32_StartupCommand -ErrorAction SilentlyContinue | Where-Object {
        $k = '{0}|{1}' -f $_.Name, $_.Command
        if ($gesehen.ContainsKey($k)) { $false } else { $gesehen[$k] = $true; $true }
    })
}
function Modul-Autostart {
    $eintraege = @(Hole-Autostart)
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

function Entpacke-DebloatPaket([string]$ziel) {
    # Das Win11Debloat-Paket (ZIP als Base64) steht als Kommentarzeilen am Ende dieser Datei
    if (-not $PSCommandPath -or -not (Test-Path -LiteralPath $PSCommandPath)) { throw (T 'Die Skriptdatei ist nicht lesbar, das Paket kann nicht entpackt werden.') }
    $marke = '#' + '##DEBLOAT-PAKET'
    $zeilen = [IO.File]::ReadAllLines($PSCommandPath, [Text.Encoding]::UTF8)
    $start = -1
    for ($i = $zeilen.Length - 1; $i -ge 0; $i--) { if ($zeilen[$i].StartsWith($marke)) { $start = $i; break } }
    if ($start -lt 0) { throw (T 'Eingebettetes Win11Debloat-Paket nicht gefunden (wurde das Dateiende gekürzt?).') }
    if ($zeilen[$start] -match 'sha256=([0-9a-fA-F]{64})') { $soll = $Matches[1].ToLower() } else { throw (T 'Die Paketkopfzeile ist beschädigt.') }
    $sb = New-Object System.Text.StringBuilder
    for ($i = $start + 1; $i -lt $zeilen.Length; $i++) {
        if ($zeilen[$i].StartsWith('#')) { [void]$sb.Append($zeilen[$i].Substring(1).Trim()) }
    }
    $bytes = [Convert]::FromBase64String($sb.ToString())
    $ist = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes)) -replace '-', '').ToLower()
    if ($ist -ne $soll) { throw (T 'Die Prüfsumme des eingebetteten Pakets stimmt nicht (Datei beschädigt).') }

    if (Test-Path -LiteralPath $ziel) { Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue }
    New-Item -ItemType Directory -Path $ziel -Force | Out-Null
    $zip = Join-Path $ziel 'paket.zip'
    [IO.File]::WriteAllBytes($zip, $bytes)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::ExtractToDirectory($zip, (Join-Path $ziel 'Win11Debloat'))
    Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue
    $haupt = Join-Path $ziel 'Win11Debloat\Win11Debloat.ps1'
    if (-not (Test-Path -LiteralPath $haupt)) { throw (T 'Win11Debloat.ps1 fehlt im Paket.') }
    return $haupt
}

# ---------------------------------------------------------------
# Win11Debloat: Zustand lesen (nur lesen) und einzelne Änderungen zurücknehmen.
# Grundlage sind die Dateien des eingebetteten Pakets: Config\Features.json (welche .reg-Datei zu welcher
# Einstellung gehört), Regfiles\*.reg (was gesetzt wird), Regfiles\Undo\*.reg (wie es zurückgenommen wird)
# und die Sprachdateien (Namen der Einstellungen und Apps auf Deutsch/Englisch).
# ---------------------------------------------------------------
$script:DebloatWichtig = @('DisableTelemetry', 'DisableSuggestions', 'DisableLockscreenTips', 'DisableEdgeAds', 'DisableSettings365Ads',
    'DisableBing', 'DisableStoreSearchSuggestions', 'DisableCopilot', 'DisableRecall', 'DisableAISvcAutoStart',
    'DisableEdgeAI', 'DisableWidgets', 'DisableLocationServices', 'DisableBackgroundApps', 'DisableEdgeStartup')
# Gaming-Profil: Datenschutz, Werbung und KI aus. Xbox, Game Bar, Store, Treiber-Updates und Hintergrund-Apps bleiben unberührt.
$script:DebloatGaming = @('DisableTelemetry', 'DisableSuggestions', 'DisableLockscreenTips', 'DisableEdgeAds', 'DisableSettings365Ads',
    'DisableBing', 'DisableStoreSearchSuggestions', 'DisableCopilot', 'DisableRecall', 'DisableAISvcAutoStart',
    'DisableEdgeAI', 'DisableEdgeStartup')
$script:DebloatGespeichert = Join-Path "$env:LOCALAPPDATA" 'Win11Debloat\LastUsedSettings.json'
$script:DebloatStatus = $null

# Entpackt das Paket in einen Temp-Ordner, führt $aktion mit dem Paketordner aus und räumt danach auf
function Mit-DebloatPaket([scriptblock]$aktion) {
    $ziel = Join-Path $env:TEMP 'Wartung-Win11Debloat'
    try { return (& $aktion (Split-Path (Entpacke-DebloatPaket $ziel))) }
    finally { Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue }
}

# Zerlegt eine .reg-Datei in Schritte: DWord oder String setzen, Wert löschen, Schlüssel löschen.
# Andere Werttypen (hex) gelten als "nicht prüfbar".
function Lese-RegDatei([string]$pfad) {
    $schritte = New-Object System.Collections.Generic.List[object]
    $text = [IO.File]::ReadAllText($pfad) -replace '\\\r?\n\s*', ''   # erkennt UTF-16 am BOM; Fortsetzungszeilen zusammenfügen
    $schluessel = $null
    foreach ($zeile in ($text -split '\r?\n')) {
        $z = $zeile.Trim()
        if (-not $z -or $z.StartsWith(';') -or $z.StartsWith('Windows Registry Editor')) { continue }
        if ($z -match '^\[(-?)(HKEY_[^\]]+)\]$') {
            $schluessel = $Matches[2]
            if ($Matches[1] -eq '-') { $schritte.Add([pscustomobject]@{ Art = 'SchluesselWeg'; Pfad = $schluessel; Name = $null; Wert = $null }); $schluessel = $null }
            continue
        }
        if (-not $schluessel -or $z -notmatch '^(@|"(?<n>(?:[^"\\]|\\.)*)")=(?<w>.*)$') { continue }
        $name = $(if ($z.StartsWith('@')) { '' } else { $Matches['n'] -replace '\\(.)', '$1' })
        $w = $Matches['w']
        if ($w -eq '-') { $art = 'WertWeg'; $wert = $null }
        elseif ($w -match '^dword:([0-9a-fA-F]{8})$') { $art = 'DWord'; $wert = [Convert]::ToUInt32($Matches[1], 16) }
        elseif ($w -match '^"(?<s>(?:[^"\\]|\\.)*)"$') { $art = 'String'; $wert = $Matches['s'] -replace '\\(.)', '$1' }
        else { $art = 'Unklar'; $wert = $null }
        $schritte.Add([pscustomobject]@{ Art = $art; Pfad = $schluessel; Name = $name; Wert = $wert })
    }
    return $schritte.ToArray()
}

# $true = alle Schritte entsprechen der Registry, $false = mindestens einer nicht, $null = nicht prüfbar
function Test-RegSchritte($schritte) {
    if (@($schritte).Count -eq 0) { return $null }
    foreach ($s in $schritte) {
        if ($s.Art -eq 'Unklar') { return $null }
        $key = $null
        try { $key = Get-Item -LiteralPath ('Registry::' + $s.Pfad) -ErrorAction Stop } catch { }
        $da = $key -and (@($key.GetValueNames()) -contains $s.Name)
        if ($s.Art -eq 'SchluesselWeg') { if ($key) { return $false } }
        elseif ($s.Art -eq 'WertWeg') { if ($da) { return $false } }
        else {
            if (-not $da) { return $false }
            $ist = $key.GetValue($s.Name, $null, 'DoNotExpandEnvironmentNames')
            if ("$($key.GetValueKind($s.Name))" -ne $s.Art) { return $false }   # Art heißt wie der Werttyp: DWord oder String
            if ($s.Art -eq 'DWord') { $ist = [BitConverter]::ToUInt32([BitConverter]::GetBytes([int32]$ist), 0) }
            if ("$ist" -ne "$($s.Wert)") { return $false }
        }
    }
    return $true
}

# Liest, welche Win11Debloat-Einstellungen zurzeit gesetzt sind und welche Standard-Apps installiert sind
function Lese-DebloatStatus([string]$ordner) {
    $cfg = Join-Path $ordner 'Config'
    $lies = { param($p) if (Test-Path -LiteralPath $p) { Get-Content -LiteralPath $p -Raw -Encoding UTF8 | ConvertFrom-Json } }
    $sprache = $(if ($script:AktSprache -eq 'de') { 'de-DE' } else { 'en-US' })
    $texte = (& $lies (Join-Path $cfg "Languages\$sprache\Features.json")).Features
    $appTexte = & $lies (Join-Path $cfg "Languages\$sprache\Apps.json")
    $regOrdner = Join-Path $ordner 'Regfiles'
    $build = [Environment]::OSVersion.Version.Build
    $appx = $null
    try { $appx = @{}; foreach ($p in @(Get-AppxPackage -ErrorAction Stop)) { $appx[$p.Name] = $true } } catch { $appx = $null }
    $liste = foreach ($f in @((& $lies (Join-Path $cfg 'Features.json')).Features)) {
        if ($f.MinVersion -and $build -lt [int]$f.MinVersion) { continue }
        if ($f.MaxVersion -and $build -gt [int]$f.MaxVersion) { continue }
        $umgesetzt = $null
        if ($f.FeatureId -eq 'DisableWidgets') {   # Widgets: gilt als aus, wenn die Widget-Pakete fehlen
            if ($appx) { $umgesetzt = -not ($appx.ContainsKey('MicrosoftWindows.Client.WebExperience') -or $appx.ContainsKey('Microsoft.WidgetsPlatformRuntime') -or $appx.ContainsKey('Microsoft.StartExperiencesApp')) }
        } elseif ($f.RegistryKey) {
            $datei = Join-Path $regOrdner $f.RegistryKey
            if (Test-Path -LiteralPath $datei) { $umgesetzt = Test-RegSchritte (Lese-RegDatei $datei) }
        } else { continue }
        $undo = $null
        if ($f.RegistryUndoKey) {
            $undo = @((Join-Path $regOrdner "Undo\$($f.RegistryUndoKey)"), (Join-Path $regOrdner $f.RegistryUndoKey)) |
                    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
        }
        $t = $(if ($texte) { $texte.($f.FeatureId) })
        [pscustomobject]@{
            Id = $f.FeatureId; Umgesetzt = $umgesetzt; Undo = $undo; UndoFunktion = $f.UndoFunction
            Name = $(if ($t.Label) { $t.Label } else { $f.FeatureId }); UndoName = $(if ($t.UndoLabel) { $t.UndoLabel } else { $f.FeatureId })
            Wichtig = $script:DebloatWichtig -contains $f.FeatureId
        }
    }
    $apps = @((& $lies (Join-Path $cfg 'Apps.json')).Apps | Where-Object { $_.SelectedByDefault })
    $installiert = $null
    if ($appx) {
        $installiert = @(foreach ($a in $apps) {
            $treffer = @(@($a.AppId) | Where-Object { $appx.ContainsKey("$_") })
            if ($treffer.Count -gt 0) {
                $n = $null; foreach ($id in @($a.AppId)) { if (-not $n -and $appTexte -and $appTexte.("$id").FriendlyName) { $n = $appTexte.("$id").FriendlyName } }
                $(if ($n) { $n } else { $treffer[0] })
            }
        })
    }
    return [pscustomobject]@{ Einstellungen = @($liste); AppsStandard = $apps.Count; AppsInstalliert = $installiert }
}

function Zeige-DebloatStatus($st) {
    Unter (T 'Datenschutz, Werbung und KI (laut Registry)')
    foreach ($e in @($st.Einstellungen | Where-Object Wichtig)) {
        if ($e.Umgesetzt -eq $true) { Write-Host "  [x] $($e.Name)" -ForegroundColor Green }
        elseif ($e.Umgesetzt -eq $false) { Write-Host "  [ ] $($e.Name)" }
        else { Write-Host "  [?] $($e.Name)" -ForegroundColor DarkGray }
    }
    $pruefbar = @($st.Einstellungen | Where-Object { $null -ne $_.Umgesetzt })
    Info ((T '[x] = so eingestellt, wie Win11Debloat es einstellt (egal ob durch Win11Debloat oder von Hand). Insgesamt {0} von {1} prüfbaren Einstellungen.') -f @($pruefbar | Where-Object { $_.Umgesetzt }).Count, $pruefbar.Count)
    Unter (T 'Vorinstallierte Apps')
    if ($null -eq $st.AppsInstalliert) { Info (T 'App-Liste nicht abfragbar.') }
    elseif ($st.AppsInstalliert.Count -eq 0) { Gut ((T 'Keine der {0} Apps installiert, die Win11Debloat standardmäßig entfernt.') -f $st.AppsStandard) }
    else {
        Info ((T '{0} von {1} Apps installiert, die Win11Debloat standardmäßig entfernt:') -f $st.AppsInstalliert.Count, $st.AppsStandard)
        Info (($st.AppsInstalliert | Sort-Object) -join ', ')
    }
    Info (T 'Ändern oder zurücknehmen: Modul "Windows entrümpeln" (nur im Menü). Große Windows-Updates bringen Apps und Werbung oft zurück.')
}

function Modul-DebloatStatus {
    $script:DebloatStatus = Mit-DebloatPaket { param($o) Lese-DebloatStatus $o }
    Zeige-DebloatStatus $script:DebloatStatus
}

# Schaltet die Telemetrie-Aufgaben wieder ein, die Win11Debloat beim Abschalten der Telemetrie deaktiviert (Liste aus dem Paket)
function Aktiviere-TelemetrieAufgaben([string]$ordner) {
    $datei = Join-Path $ordner 'Scripts\Features\Telemetry-ScheduledTasks.ps1'
    if (-not (Test-Path -LiteralPath $datei)) { return }
    $anz = 0
    foreach ($m in [regex]::Matches([IO.File]::ReadAllText($datei), 'Path\s*=\s*"([^"]+)";\s*Name\s*=\s*"([^"]+)"')) {
        try { Enable-ScheduledTask -TaskPath $m.Groups[1].Value -TaskName $m.Groups[2].Value -ErrorAction Stop | Out-Null; $anz++ } catch { }
    }
    Info ((T 'Telemetrie-Aufgaben in der Aufgabenplanung wieder eingeschaltet: {0}') -f $anz)
}

function Debloat-Rueckgaengig {
    Mit-DebloatPaket {
        param($o)
        $script:DebloatStatus = $null
        $st = Lese-DebloatStatus $o
        # nur Einstellungen mit Rückgängig-Datei; solche mit weiteren Schritten (außer Telemetrie) bleibt Win11Debloat selbst vorbehalten
        $liste = @($st.Einstellungen | Where-Object { $_.Umgesetzt -eq $true -and $_.Undo -and (-not $_.UndoFunktion -or $_.Id -eq 'DisableTelemetry') })
        if ($liste.Count -eq 0) { Info (T 'Keine Einstellung gefunden, die sich hier zurücknehmen lässt.'); return }
        Info (T 'Diese Einstellungen sind zurzeit so gesetzt, wie Win11Debloat sie setzt (egal ob durch Win11Debloat oder von Hand):')
        $n = 0
        foreach ($x in $liste) { $n++; Write-Host ('  [{0,2}] {1}' -f $n, $x.UndoName) }
        $nummern = @(Lese-Nummern (Read-Host (T 'Welche zurücknehmen? Nummern (z. B. 1,3-5), A = alle, Enter = keine')) $liste.Count)
        if ($nummern.Count -eq 0) { Info (T 'Nichts ausgewählt, nichts geändert.'); return }
        if (-not (JaNein ((T '{0} Einstellung(en) zurücknehmen? Vorher wird ein Wiederherstellungspunkt versucht.') -f $nummern.Count))) { Info (T 'Abgebrochen.'); return }
        Modul-Restore
        foreach ($i in $nummern) {
            $x = $liste[$i - 1]
            & reg.exe import $x.Undo *> $null
            if ($LASTEXITCODE -ne 0) { Hinweis ((T 'Nicht zurückgenommen: {0} (reg.exe meldet Code {1}).') -f $x.UndoName, $LASTEXITCODE); continue }
            Gut ((T 'Zurückgenommen: {0}') -f $x.UndoName)
            if ($x.Id -eq 'DisableTelemetry') { Aktiviere-TelemetrieAufgaben $o }
        }
        $script:NeustartEmpfohlen = $true
        Info (T 'Manche Änderungen wirken erst nach Abmelden oder Neustart. Entfernte Apps kommen dadurch nicht zurück, bei Bedarf aus dem Microsoft Store installieren.')
    }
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
    Write-Host (T '  [5] Gaming-Profil            Datenschutz, Werbung und KI aus; Xbox, Game Bar, Store und Treiber bleiben')
    $gespeichert = Test-Path -LiteralPath $script:DebloatGespeichert
    if ($gespeichert) { Write-Host ((T '  [6] Letzte Auswahl          zuletzt in Win11Debloat gewählte Einstellungen erneut anwenden (Stand {0})') -f (Get-Item -LiteralPath $script:DebloatGespeichert).LastWriteTime.ToString('yyyy-MM-dd')) }
    else { Write-Host (T '  [6] Letzte Auswahl          (noch keine gespeichert: einmal [1] oder [2] benutzen)') -ForegroundColor DarkGray }
    Write-Host (T '  [7] Status anzeigen          was ist schon abgeschaltet, welche Werbe-Apps sind da (ändert nichts)')
    Write-Host (T '  [8] Zurücknehmen             einzelne Einstellungen wieder auf Windows-Standard setzen')
    Write-Host (T '  [0] Zurück')
    $varianten = @{ '1' = @(); '2' = @('-CLI'); '3' = @('-RunDefaults', '-Silent'); '4' = @('-RunDefaultsLite', '-Silent')
                    '5' = @('-Silent', '-CreateRestorePoint') + @($script:DebloatGaming | ForEach-Object { "-$_" }) }
    if ($gespeichert) { $varianten['6'] = @('-RunSavedSettings', '-Silent') }
    $wahl = (Read-Host (T 'Auswahl')).Trim()
    if ($wahl -eq '7') { Modul-DebloatStatus; return }
    if ($wahl -eq '8') { Debloat-Rueckgaengig; return }
    if (-not $varianten.ContainsKey($wahl)) { Info (T 'Abgebrochen.'); return }
    $argumente = @($varianten[$wahl])
    if ($wahl -eq '5') { Info (T 'Gaming-Profil: aus gehen Telemetrie, Tipps und Werbung (Windows, Sperrbildschirm, Einstellungen, Edge), Bing- und Store-Vorschläge in der Suche, Copilot, Recall, Click to Do, der KI-Dienst, KI in Edge und der Edge-Schnellstart. Xbox, Game Bar, Microsoft Store, Treiber-Updates und Hintergrund-Apps bleiben, wie sie sind.') }
    if ($argumente -contains '-Silent' -and -not (JaNein (T 'Jetzt ohne weitere Rückfrage anwenden?'))) { Info (T 'Abgebrochen.'); return }
    # Sprache der Wartung an Win11Debloat weitergeben (wirkt auf das Fenster)
    $argumente += @('-Language', $(if ($script:AktSprache -eq 'de') { 'de-DE' } else { 'en-US' }))

    $ziel = Join-Path $env:TEMP 'Wartung-Win11Debloat'
    try {
        Info (T 'Entpacke das eingebettete Win11Debloat-Paket ...')
        $skript = Entpacke-DebloatPaket $ziel
        Gut (T 'Paket geprüft und entpackt.')
        # Win11Debloat läuft nur unter Windows PowerShell 5.1 (nicht unter pwsh 7), daher fest powershell.exe
        $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        & $psExe -NoProfile -ExecutionPolicy Bypass -File $skript @argumente
        if ($LASTEXITCODE -ne 0) { Hinweis ((T 'Win11Debloat wurde mit Code {0} beendet.') -f $LASTEXITCODE) }
        else {
            Gut (T 'Win11Debloat beendet.')
            $script:NeustartEmpfohlen = $true
            $script:DebloatStatus = $null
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
    if ($bytes.Length -lt 200000) { return (T 'Datei zu klein (Download unvollständig?).') }
    if ($bytes[0] -ne 0xEF -or $bytes[1] -ne 0xBB -or $bytes[2] -ne 0xBF) { return (T 'Kennung UTF-8 mit BOM fehlt.') }
    $text = [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    if ((Version-AusText $text) -ne $version) { return (T 'Versionsnummer in der Datei passt nicht.') }
    $tokens = $null; $fehler = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$tokens, [ref]$fehler)
    if (@($fehler).Count -gt 0) { return ((T 'Syntaxfehler in der neuen Datei: {0}') -f $fehler[0].Message) }
    $zeilen = $text -split "`r?`n"
    $marke = '#' + '##DEBLOAT-PAKET'
    $start = -1
    for ($i = $zeilen.Length - 1; $i -ge 0; $i--) { if ($zeilen[$i].StartsWith($marke)) { $start = $i; break } }
    if ($start -lt 0 -or $zeilen[$start] -notmatch 'sha256=([0-9a-fA-F]{64})') { return (T 'Eingebettetes Win11Debloat-Paket fehlt.') }
    $soll = $Matches[1].ToLower()
    $sb = New-Object System.Text.StringBuilder
    for ($i = $start + 1; $i -lt $zeilen.Length; $i++) { if ($zeilen[$i].StartsWith('#')) { [void]$sb.Append($zeilen[$i].Substring(1).Trim()) } }
    try { $paket = [Convert]::FromBase64String($sb.ToString()) } catch { return (T 'Eingebettetes Win11Debloat-Paket ist beschädigt.') }
    $ist = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($paket)) -replace '-', '').ToLower()
    if ($ist -ne $soll) { return (T 'Eingebettetes Win11Debloat-Paket ist beschädigt.') }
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
            $env:COMPUTERNAME, $os.Caption, $os.BuildNumber, ((Get-Date) - $os.LastBootUpTime).TotalDays, $env:SystemDrive.TrimEnd(':'), $frei) -ForegroundColor DarkGray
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

###DEBLOAT-PAKET Win11Debloat 2026.12.28-r2 (MIT, Raphire) sha256=ee9297c2340194a5545a982d140b1b9b3ff65ddacca4b9557da5fc640480b7ec
#UEsDBBQAAAAIAAAAnF04Lg+Tl8kBAIfJAQAWAAAAQXNzZXRzL0ltYWdlcy9tZW51LnBuZwBMQLO/iVBORw0KGgoAAAANSUhEUgAABLAAAANMCAMAAAB7CKQRAAAACXBIWXMAAAPoAAAD6AG1e1JrAAADAFBMVEUOKo5UfM8JKIf//////Pf/+vX6+vr1+fzx9vvz8/Px8fHo8fju7u7t7e3m7fLr6+vh7Pbn6Ojn5+fm5ubY5/Tj4+PY5O7R4/Le3t7P3+zJ3vHZ2dnD2+/U1NS+1unPz8+21eGy0OvKysquy+XFxcWU0/atyN6myefAwMCpxdu+vr6gxuOjwdm6uruawuWf
#wdmev9eJxeeVv+K2trabvdaYu9SOuuGVudOxsbGQttGFtuCsrKxrv/GdrMWpqal+sd2lpaWioqJyqtqHosadnZ1pqNhPrviYmJhjoNaTk5Nxl79bnNWOjo4mrf1EnvlUl9OJiYl2iapNlNKEhIRBj/sfnP6BgYFEkM99fX1SiKodkv81hft6eno8ic5fd713d3cbiv91dXVieY8zhMxzc3Mxefwbg/8zgMZwcHAzcf0ofskUffxqampXZKgtaPwgeMdmZmY0Z+AScv0Jduodc8Q0b5hTY4AWdMVhYWEVccQOZvpcXFwRbsMtX8ZeVmhaWloMbcIJaN0YW/dWVlYAa8sFasEA
#asgDacEAacUCaMAAaMMUVuoAaMAAZ8AAZ79SUlIAZr4BZboBZL9TUEwUTvkCY7Y8UnUAYr4lUq8SXagEYbIHWdEAYL5OTk4EYLAFX60AXr0GXqoAW7wOTd8IW6QTRP0AWrsWRelJSUkJWZ5DSE8LVpcLTcNZQTITQ9kQPfoNU5AAUrcUUIYPUYseRpwIR7cRTH9AQEAOPs0+Pj8VSHQNNO4sQFwXRm88PDwZQ2cLOMEWQ2oFPrA5OTkbQGIgNYc4ODgLLdwbPVs0NTUfOlEJMrIGN58wKm0rL1EJKcgjNUUxMTElM0AlMj0mMToHLKQnLzYDL5IHJbUoLTIZMEUrKyssKSUt
#KCMaLDsuJiAFIKQEI5QEJoQmJiYNI2MiIyMDIXccITEgICAMIEQCGX8CG2whGxYLHkAKHT0HGVQDGF8JGzoYGBgIGTUHFzEFDWIGFi8CEU4GFC4FFCsEEicCDT4MDAwCByoCBBcAAACAShv1AAAAA3RSTlMBOIl4TymWAAHGHklEQVR42uydz2sb6RnHk9xa+gf00j/AVKBdcDCB9SndSw8LAV9aQQkBO5iFBbFlbz7UV7E3s2jZ4xB0cVVYtGDjHIQXEZZ4HVoIyTkV2Q5lpAgZJbVJ6PNjvn5fzYx+eUbySJrv87w/NNLa3mA+fJ9Hr0c3LN28dfrLeSz9b2K9G6jeYJ3F
#VXe0OgmqlaA8zzP7eVWrRTkNdSLVVYWuRQvPj6Gz2KLf5u7pvbzRR3kIF4ZpNZZu377N89haS1B3xtT6+t27N29E6db5hw/n5+kAVg+akFfpBFZrlLzWAC0ssHhEa1rAsh7ZNIrg14XMMwPW2b8erM0AWISmsK4TWMEYLHry5s0IXCXCqeSBFZ9XBlB4MIZSZqz6IEVL2qCFH4WnaAV+4JkAC7LBxFM/ykLomgmxAKzON3fzwxQJqUQsFmCVJos14PLtOwFinRJ20gOsJGEVZtT8AstLr1pYr8K65BTBKrMdwSVzcYbI6nUfoyAcBa384pWFdgzX2u11C1k34a7exyPWeQas
#ZQWWlw5gDQEXieeLt6Q2602zSUl68+YNP37bubi4uMQQv3psYF0dXt3TBx9dL7DSYrJGgssiFrXaM4eVTmDNW8sqbcDq0qDv4bbbRKbXjUajViuXyzusotFOkS+Uy7Va7aTRePW62SSACeWmDSzvq/UcazmBZcdIrYFYdj34ftbN9gxYUZpXfwXNDliAk7+lB7KqWp5LnFJICZ+2oS9k4viCBqVI1yJJ6dVoNAldLn05pdEAYMWoDDuP/5jLxwCWaDbAgq7BYUHr6Lcrq9LcbD+Lp7k8xeCRFppUCdDL8+nEky7Yus0mg4qN1LbhlNEup4koFb9Qcgm42h2pEynDxSKINTG2
#Wqf3AKvxNI3zDbfxbuEkmq3Dgu7eYJ1/SEspmAFrGRzVCF5NAq2OZai6HcYJX6Hyr1EGqIAp4ZOoVNqj4NQFQcnaFQFolGK6hFvN9tsLsVScvELymNfJ1HUfrF03sIRUMYA1K4eFNhYM1vuFBRb9Hs3nOVFvCdUiYTOGur/IP7dHrJJq0CNfVRNWbW5zbgNUhlOVvb0KR6micnhoyrUSByW9fFcFB7ZbLO0wtZoe41HABWzx6E5usOhEQy4dwFqdD4dFFosNVmqa7fMNrJalDFgxkCXLmOqIaG2RrRJWbbKUVCzG1F7JqRCjLIFVVUqdWFUZkMMEY8btqmC2Svu1xqtmu2U3
#3IVdvQm7753H93KsMSG1gMCaxGGhi3UL7fbrBtb0Drd3z+YKWJ7nLSmsAhrqtbRbRU/z4hKsmFXbzCqGlZBqd4/kg8qhoKxyjKkKh1N1KiQpF4EteC2CVkfxNBaieqTgiYbcpUabK2zCrKJBsz6IpUnIlVTjXaZxHdbazRu3Pvi4WkxgdecLWB4pA9ZYwGpJ36rVettufL+jvgqs2hOV2CORGDyUw3TAGVIFG8fxfVeJpNAq7lLslAladHZLCsSR1qrHCpxoWHZgEYNk6YvhNeFpWs5fjWBVr7fIwEItlAErClhR3OrwVX4rsFzcLBQ2twErmCqHE6TiNcSsJzSOCFSIJwcH
#kqQqJzjmTw5/CZaaLbZZNIr73NVqe2y1LiY6/t6iEw3xgQVkzSmw4LD6tTasJvwlCWCdTx1YvSUAlpcBq0+XoPJC5SBfdOW9QN9ZwVhJ0xzGqgJc8YAAKNqQhFP+Ds8EVPWfEVUcwRZBEW8nFotaHnbwXuF45xu6eqLBZDqABc0KWOM7LAAriRPu2CXXaweqYjavxtd1gMrDuqwN9rEFqgurpBZsN2sMq4L217W7viekClaBRyj6ngRoJasuPEcp+ISpHOU7OUot+vbF7xhaHcYV/crKQisUxa/Tr+4QplbyOcwkXmK+Yzj7v4iO77BU/e13yiHAeh+z6Y5NssA6Yy0BsBbU
#Ubl+xJfYKVm0y+65RKuHhYJlrUpSBSqqDKywPAGtaDGDghbWk4OQoi/CcankO6KrRR2tnVrjv2S0ej2CVpeEPnsUsVpyoiHPsMKcdmCt+RFQfIelsh3WEGLdSO/trzJgZQKwOm3YLJdpRc6KaAVnRTLOCm8EHlE8Mf5KJ7gqFIGRnMKMNYyuqk0th4KgxSqWuA3vdrr49TOnTAOiezQIpxhQK7Tk82l3WKvg1cwc1rwB62xOgNW6spRTaQOW67pegkrmixGyBFhMq2LBFILSYVfZjfVwg11RBVCFYfXsoE5gqkeFLpEyVsvBsQfpaLmtbug2bBEnGvJMK55zBC1mVoqBZTR9
#hyXTEGC9nz6w3g3WAFhhjdbgJ2HAU+yshv2VIJ6YptyAcDGgYa8aB1QaMSVcl4XmZoP6VgV4Kz6MDlZxwFnpanSEtjlIFbJUQBMJfJIdHuvgBRFBLYehtas/137tVbvbIwFWgV/e1jfruRW1VjRoQ+JNThUXWNBc3dlPMYXQhddoh/X+2oDVmxhYUBLA6mTASgZYoYuuyTjSf4oOLe1Guej3rfxCEOfVcW5BJqNwGSgTpJhSThlaQXiIjby2n2fyFey+VoUkRqtIuV973e52hVpR92gQSkk9yAvRS4vDJQcWUiPaYaXysyYYWJQKrnRWgp24x0NnVQmGeeImo1EOCxFL/ikG
#bVzBXO1p2+qReT9QQ5JNlg6hiK5osRsBPJKTC9CyhJ4WGy2iFvezXrdb3fBvcOf0nvorbVvRyku6HBYrCkzTA5btr5A85ghYrN6iAcubtkZYpBkpLq/0EIPyikvBh6AV48quBMOwgg54IGz1taeuJFM9RlCLXZ8YrZL24Lu94D0a6EQD80osFaW/chOLMxXAiqTSDEpCSewG9rBSByyhlIw5ABa2CZArKZ5dE7D6isYrEgv1Mq2u9NrbTS4FC2hcCa1K4BVCEwrgitOwagSontXrT2mSwYELUTLUsjtbvtEqkXxmdbr+AWb5XfYe3/VhlZeUB7LyNiUOazCapumwgmWhbmlK
#icMaBCsa6b31VcRf4abGXUHutSi6QTa2AmzjQpCuNcqFDeBKKkHHelMQgYzoX42HK0YTJYlXCZbu8Kx5ZBTRi2dIojbU0rDWbF8QrpRYHf3UiRUOTeli5WgBulhjAAvDFh4CWLE1QQ9rGqUhhzJraYGV+F/gdNJTDkLu9SgesPAf6+q1tHNFuJI+u+Cq1H/cCgsmUiXYbgexgCuJMK1MPH32VFTXBLoMvzQHmK3+jpZT0dLwu1qj2aJfzndyomE1x3ji4BRX5XNKW+/pBNYqBeU0gXXJJ0keZrPOy/IBqxNfMd4YnCagZJZ9iuRNSC7rZS6bq78WLs0VH7kyqvaHhSwI1WAI
#V7ZAI0mjZ6DWS5nlWUzIKGahqdXfhNfSkG0Wmyw64u5bqBUNVIc8oZeVTyGwSKvTd1iKq6DFWl6HlY7b800HWG76gDW51UKrvdNu7Pi1IPWtWPYt+KrRzILCzfZQj90u84AmrKEtBKwZxh3LFwgbLaaj8VkllkPdrHaHTjTogVGEnr/iSTeUdPXKwEoMV1AEnKYDLFR+BlXYp6KHNcm9r1LxAfRpvMuVO28a3cJy5d/LVVxtbqIWrARwBU5hh3owUA6GjzDYuArrOSXH85fPsX9pngnzi0KYdUy7Ywqorw2/7zNrjxvwp3/K44i7JoJTNvws+ljYDYOWKiaw4p/ISgJYFJSs
#ALhEaxmw5hlY7jxqZNOdYeW5ze8ZV/aZK9AKuILQeY+sB4fZK42BYlIptiglJKOgZTe4CFmUIWb57SxS4/vPPvkYkMrpggcy8ricXmCtUoSVnMOyDZZ1gdtYaxmwpg4szzPAWm5aDZIFLDFXzdpD4Ap/2RxU2GFp2vVgP61kGFipCCX7VafqkEo7JYdDRFfpP+SXsoRbsFwmLNnIoknM1g+XzDLIcmqNhxsbn31KyAKokKb/zjPu35BKYE3TYVFii4eWxcoc1kyA5RlgJYWolLerrmy7WoSr8l82GFe4I18krGTB1pEl5LD6kKUpOuACrVgs0semDpF8xmqRkppP+/v1unCL
#KQVehaBVx3L8NNTS+kGhddz4+s8kYtbHK2ATB0424MC7bPPL6rAMray41I3Z99oHnxR910vf0asYNSDvsjJwLIkNVXcFXOFux0FaGZFnobCa7k6YVvVynYbwokw+CpgyUBolehG9SslVZdvll4xRFeIxJ/paddaxTP6Bh3rj26379+9vELE2pDL0uSTkQqCTRckCtShEoBNWVt5SNLZomQBPKbgV6Z3QHxdSCtAyYE0XWAlxanGBdfn/1eJzDCNwZTfd8TE4lAotqGwRq86kctRRBT9XlcPSXl+QIj8UurhbopKRuYVGV1SZCHgps2C1XtS+3NpiZJHLUmTp4Qae0MhigCme
#+FEMYM3ujjNrGokBS/GEoEQPK3NYUwRW0sZqAYHlwVz5m+a3wJWh1aNKUA4lT0h4LLZXEDkqHgdlKv4UVDwBUz4NaUCV6GSV+HW74Beo5futOkMLEVkjqtc6Fl6dNL7eUhUUWRuffkwmC39SCGwxpWSR677SDKxpOaz+8lD9Veaw5gVYCyhzrp3VLG8YXCmvwshy/AFcVWmucvIEHVDsE7KYVZubxlSBVKAUxaO9R4/oW0hQknhWX4fZwEutl226iFritbQ+5AxDC03+EyoIjQRZhY1PCFl5FhwWBW1YQqmlBNYd8OoyU+qwznqLAqwwslqtDFgRkka7HGSw3BVwEvJWKhtZ
#4JXgaoensuxKxe1tYRVIZXupPkIZUI0WwKV+y6oR2Wu9hM3S5emJqQxlvKKCkPW5zlQa+i6LsARIqdfiQSHXkRaPeM5PDqy5ujkWqkLEbHtY8e+GPOxFqbqLzJDz2xmnonEl7iqAKwYKKDKwJqzauKJZaVWRItCGFYq/irIKwvZK2hOBW6gQLZ+l04kpDl80/gZ3BW7dJ/Eph1W03Sk1xGjRYt/AIYH7OMQB1ghwrSWHLABKtvoYSZEBKylgZe8JTiz5fwy/M0iSCRtMTqVEYZAlsNIUoWPFUlYFXJUm4h8SnEc0HdFCoUkIPKrSSuK9/bdAlkrc49rto5ZC6yWIZUrEk593
#tgo+qihpUNKV+77L+shvZvGEA+861HPlZgUscGkSp7WWuMcCrgKt97lxWKylAJbrugvaYo/S5UGGDRwTRS0oRAlzS1QCrrTdrrhyiFbUsiJt4x7KIlMBYlFG8aSw0h1vVEourFXe0yQD6JLZtluGWrul6sFT/2971GmdSH34qiyAMv7qc5Y0s7SXpWbKWKz+gw5wWKz0AStErWR6WNjQgpiaw5r4fn1XUQpvLOrF1OIdCw0L7wxStvUgQwHFIHBFAzOWks6ceHNwBx/tvMPnFphWcFYoLO3wEQVrJWkcliwSFR1wVuK2JJlesq3KVQ1or3RJrSIbLXZaKllfNb7cKjCvCoQq
#hBKLm1mFAh1//72eFxUgYWccViLAiqkRRxuS7rsbbFl5Y1bOSqaBSk2vvXU1ZVXghNJjomVxV5t2+VahfGRMFRaDK+EVijS1Vj6scE9SkUDKphVNOsAugyuZzEPSUZUnxZOwizdY5eLlFZ4g/dgchqZfHT7XfPHzDnhFYSyWsVkFPpelhxxoomUlh9RevFGMqpCQFb+ZpctoxXdYGHZlmAErA9bs5fFQXBVsXGmgIa5bIKtkuu46S+9qRwvBy6aVnuAKwUoxxQuqQtSFWOGtKIEsDpkUWvBX9NCnFU28tamFT4L2oaU260Xz28KW8kpgpcGpYpdVIJf1yUre7rGrtxK3hbwu
#YEHTB1a4hcWJJtbkDuvs7KfDw8MfM2WKqcMfDw9pli0GBy0keZbCyNr/nVJCXqMv0y+hiwlNDeywBCQvQIZ+VPMSXMOER/rj+hsVdqcPfvebCfXr3yyFfpvLjWxhcYJXkzusw8Of/vnv/2TKlGls/eFXmf7P3t2rSK5ccQC/cKCgzCi4bgwNRhiEA+FUXHwXgbHAIAwKDAJHlRgcVOBA4YUKHPgB9Br1BmITJwaBQ8UKiwsVn2gXCnSr1VP00js1Hz09u5qd82N09DHVHf45VV3Tc6dDLEcmheHi08jyx9MDi+KKkCf5iZOYm5tYWq3nUI4N1gWL7u//R3lFyFP8zEnczffx
#vaPrsZbTRqynBtZkCSFPUHAS96u7WiwvJNXZ9tEnd1jUYBHyFIK/fknCX8xN/D8Tnm9peGhK+PFz7y0h5PH+y7csWcuDeQTAeMT1A+vd+Wr7UXQf1kcKLEKuJeUbBh5ncH8eJXwvuoLdl2rshD/VTXRfw6mEJ48PLH/3hMAyhmaOhHh/5RvGKq0bSDvdpSw+iEHbNyMA8Jhkf7LjURBOJyGwzp3vw/LHczssRH+sZwwxhXhbnHNo7ApvKyFv0H/4hkG7eL3xBaOJBaXKxxyGuhE8guW6D3QFPCJp+KpJ+Emkw/o0psL1MbEuDSzsR7TaH/2g/K3xhxtHX6YR506IAddOC0WP
#xs7NOiQUar/IG3HDt4vtcbnlFgmRQenQ9A1jmW77Jp5FJzyKKc04h175GsQW3b27p4WXBpZxTeXsvnFDNnQW0aE1YqfQyKRzet/UmUCDzrqqWxDH3Fp0eCymdpaQt+BHvmEsW0408Lsk0CqAfT9UAPnIYu8EJ4xHgdIMtHrMlPC8xQpPn9Fh6Rz1vnSywsFqLQYc2rxzY1tI1xeLm7LRqXZwtew6nAqLSvRoVduj2Etqschb8E++ZWuHFXTA77bTNRvrdCx2Y8liXVhTB01+b2Kp7iyv7g6sd+EULh7VYX2MBtYqn0RbmKrThUurNp3sUnZollo4ndvZVaorZW7qTOatyV1T
#yKwzjcy0pMAib8L/+bZBuwT3rGEVfTowaNtSQRJr1aQIZMH4PRD5mWiHdTYVDHffRXdg3R9YxlWyGuqunHSJ+bgUCrHs0D8+BNbh3BVNn/aNXKZ8KubcLH2BskmlyWkJnrwFGd84kMuRK4BH17AqGJpsypOhvnRKGDAtpT4bcBZY0b8qDDUSWEG8w0KVl9jlletLLCZXqhBY0vWFc1M25W0nbd0tow+sKbeLrkSJpZxyWsMib0DDNw9kyKuE3yGsYe06XcbXsDz2CR4FvQJQZ4kVDaxTh+WdkuviwLKGV26CdlEl5pMrOsQidFh70WadayrV2jrrcmFyrMsu72Wh9hJTQVNC
#8s3r+SsAcnHxvPLYbpBaAOSDHGqIjMl0H+gSeATrFXAOqmf85MEOK5zeXdxhBdhptHLAUaEyqEaLakCL/YCzaFp/aWXTYa/aDo063PRohfBjVEuBRb55v+avAciQVxGQy3TIYSjrhkVX78uTlPGIpOKr6v59WMHZRqznd1gW8faweLqxYeOovzxURF/s+uxY0CJNCck370/8dWCiDHkV3+muRdjp/vAa1vN2usc3ZF3eYQUmHGv1zNmf5pyqub0xtHGUvAn/4q8FMH6/hO8akbMk4S/i5rH/PufhDov++JmQi0z81Uj4A77ktzXEN2SFDosCi5Cr+z3/pnyZ78OKt1jUYRHy
#gv7GyTWnhNE1rJBWFFiEXExzcr0OK6TVekeBRci1/YaTK61hnX1jA3VYhFzbnzm5Wod1mhCGDuuzoKLAIuRyHSdXXMM6/oRCgUXIVc2cXB5Yce9inxJSYBFyuT9wcvXAog6LkBfxd06uHli0hkUI7WjYhEd2WNFPCT0KLEIu81tOXm4Ny9c7OiwKLEIu8xdOXiCwwtYGmhISckU/cfKSHRYtuhNyPT9zQh0WIa9Ewcn2OyxjvyBE+pc7ZKMEJ09388MPP/zxMa4VWIjzPBu0d0L7IDMHxj4Em12L9IWlZIvec/LigfXu2YGFXZ4wvhNoP4fTaB9gXAucce4PkM7Y+2EJlaPA
#IluUcvIlO6yPFwUW1gB8v4MCjbEH68l41mADNZr14emXJgwIgSXYLmHAkh2TaI5jQv1k2PEKqzWwwi8pushm1JxcGFirRwfWx+CSwEINUM/G9hKdswfryd+gtUsB7eLPxrrjL9GhxTDA3jJmxhIqnA268Aa+Hl6Ht68Lbxg6rPXGV0cLWmQj/s3J9gPLoITEoLHodCtm/2Rq2wnnrm2VHUQKueisxUm2ckKDuumwb+WMqPxotMEaWNaIdjxWa8dWWoujOAz2F0a1bWfQrIFlZ9H0eHhT0VtCNuGGk+0HlkUF0Do0BjWAQoMSUtvvwNM9MGCQI0oOAIlCbCGrgEE6Fb7up1Ps
#HQMrBYGo2aEKKHxZX9cjDgl4+/HYYfmyG9z6pnyiHotswY+cvIbAsjYHVvSIBguofC1B4B5Krave6AyqQaMC1o4N7CYngO27lsFuL1se1rdCYBlXQ4ko4FBLkK4DLoYa9rNTO6HVHio8DFxa4IMbODRDX44UWGQD/sHJhW5CXH2hwDIlAOQDYgd7g1PCppGDXhxa6wponMUc5OKWEsTSAhucKwF65yrI0a5CYKGC1GCeJHtr9zBiCp1/XQ6dm6y/6CC1WEI9AEhEBcm80BoW2YSRk2d9SvgFA8tiXzDgPc476F0HBdoMdu2A1mAODdqRQ9U0bQ710kJqDR6rgOwssOyUwGBZ
#VcI4QooDg9q/LoMWcWyrNDkGVpFBcxi7h1TQhJBswu84eS2BZSxiv4fUuBqapYAO7ZgDsMYaLKBBHBgcsDWwMmucr2hQfh5YWECnQUlQCmqnYMWgcZJBkmXHwOKQrOvwOgXgghKLfH0NJ68lsBCNMa4H0L6kM9/Nh4e6YtAiFrcdlprGcRwmJ+4NLOMENC3MGpoGlNOM9evrzJRAZ506BlZVQm49tKoA6GjfO/naek42GVgfPnw4Dyzse+fQSQCNNmXNsVNCXBoo1sBa/GNf1z1TDwSWxQHSNMU5STM+o9mDWNA5RA07h66+XcMyO6jRWkS3FNDQvnfytX3PyZU+JQwXcd99
#fE5gGRRQtqJO1iQSsIMecSjV0Ge/sHfGKrLbUBgOLFxwcaslMBCmGVK4STWEEKaJIODGRUCtHsCly4AfQk+Q3m/gN1Dv2qUInPqvUggmR5ZPPEx24HJX996F1Tf2kXSkc2Rv8SN7R7tPLVhejn3PQz40dtQXfydY9S5YahUsYsmLYbxyOsOj5efKcdQKjr1T+4EFKw68Dh9YyezFTsPhqSsrrMI35lIVXiVYgghW/KQju2ARWD0itYOHi+/FCdPqqpfUWQPN+irqREHfCJZhSxtphbUK15MFdz2Z4InUGncGGi4+bissBWh+FLRPEUWFwrelqwr5Vli/pIq0MgqWMPdamxEg
#8jg96Sg0o9HagogwrhVEx+C5bDu6saANDM0AWp3GE5zWjrZwbdd+rWfXdjLQcNXGacs798I3Zq4KWR8J2WzS9bmPhP8ILwoWIHv6wvShcrEmnrV268C9FbCPJyZZiRN/gAyMXpSthIU3wI9VIYtgiWiJkSK3YJFnYjHP5ycFcZF0boWUd1aQ+l2Xv41P02zN8scaCm+BP6pCXsHaV1jRZhcsAa6KmwSpUHhH/FUVcgnWnUTlXmHdM58OainPaIV3xfdVIesKS5DfFX4pwSp/br3wDvmtKuQSrIcalV+whPJOqfCu6KtCLsESxdq/QMo21l4nWOXffBUKG0tVyCFYolbMrlj8
#YdgUwSoUslBXhSyCJUq1GSY6Ej/zUQSrUHg1uirk2/wsRlZY6dwaRbDeKp4eUV4evjHGqpBJsJJOSRE/olW338fKL1igxwAP/V8bZIvMnyh8VhJI9c38jN8BP1SFPIIlK6tk5GC+yAoL5KVqF3oEpgn0EqMDfV0W6z87kjJhZ3oJzN1Mn4q3XsIGC3oM3EiF3PxeFTIJ1ouK9ct+7Pz6esFa1OmokPbJnCbc7K2ZUy0doVFBesjHrtRALf89Nfr36Hu7njKKSJyS/j51KrxMI2PYeEyHhfbeu+QRKWSQuGCP4vQStTskREhjxL9f3nqeBnjx3sw9H8+O/B4Zi23c7t7acMc5
#OaEPHbxcSPLtF78sMGeIh8p+pjz8WRWyr7CY/6r3XyEVvvsEoXosWD6o8+JGIgQkwQqxgmhrDyKKLXhcG3XdeiiM5ysxsRHqTvxsok3RIAriZ0I6QxrFJzFSvw1G7YMnTHWQWC6BgNSImafjgr33QfJ9hzVSPDswHiVLuImCx5YLayPdsVyT+NPcvsbV8t2DaEt6c68+2Pqa6tIbM28OcacBkZCuzId6vPptboT9bldXOI+BJB5A2TCehb+rQj7BksVV+qTjf199zyRYtb4ChO5iomAF16gJYGvb6mJBznDfGAbbqj62B9UsS/3czESEXrV0NoYjfKe0p25sm4VgleksvFYW
#GKKfZjbeeHbFdBaLWYjIOAw9nCHOs6AftHKUZl3OH5VDp9oZRJi6/jI6ToS5vfRhOnjfusCZaWXRnMzMpHkEZwGZGBXn72FV44LtO2Wjy56sMkTEib3nKD59q2yYuk6vEzVqCJwBQx/6mL4bGgcf/RMcG1KVGs4fG9/Nrhs4PxHPYhYylw6EuT40NLeqAzrbTFgTaDJqBFzLw1NCrQbE6zawfa8szHPN06pmihdi+G7VNCnt15BgqnqYeoD7HaY4aVGsDPxUFfI+EopmxfNOvYQMgkUYny8OaGtb63CalqMxJz8dtOn7Zz0RzQdHVfMve+fvIjtuB/CDhQEHlnAMATUioEpN
#Ku1BwE0MARNwEXBzhZt0LlKoDKhIcxAOcvG7IhwEUqTzXxCT8iCYkE614BoVUXHVl8cjhUD5yh5n5vl23u7crvf2vdVn1j9k/bIM++Err9cThGyum+pam1yVAgoijbNQMlnpnMqCQp93vPSUScG92rf1rva8lHSQVNXRbVR5xRwrFM+DqL0mA1jgTeDUN7nJu1wEQbAh10692oq0FpsvaexHZU29F5IVvq4U6UdqcbdlKp/fcgqs9R11PFdchLz0lvbgnGFF29hCVszXO6wfO+yzUu4bn3OVM6BtUFirknTsd2XnLHSkafdKUgCmJFOi9Iy12jlN27q3tG6obvbNUJLWsb7b
#Ve219EJIsbOlkFGEtqBqpDjuynPajM4C5ZLRutrbkWBHtaestXmuqAILI4UaR3Y9dqTQNZUVMd2u6OWuqfYC2wjTaPt9MbY8VHP+VdXuk7EezqdZ4rEfHEVmTy13s1Yv85s/FwrrzVpYDnRxrRyRpqXAdM31iAaqAoClFpz1QnY8t8xVIgQu/SALAoqHWJFqD1OERgfoJeeeyqCJE20IounJYPJKktE7bKXOQy4V894Skzde0xGsbworuM5bbDSnXlTBkRGoAed8z7wm2mM73oKkPrA2YHXbNaTVhFceaG0U0S423opQtB027oguZ2FhjyJ4cKMs91BzH3jrLcrZhiYfifOe
#dVIE0SoyaF73BGKnog5BcqDDwIA22LxjbRzoSKQPNdOatY5CUNwD7zsCoSo1pvXeFsJNw1QiVHnwAwVeYU0HVAZJsbehKoLvabRkv+9NIbwFzQ5nFnjvyeBDXg97F1rmAxaT3BvVkCawPrQ5HPKJC2WRXoP/UP6RJR43wjp+Vo84XPJXwlt8dYuwwCsy7IXgpWO6IjkXPVdgQdMY6vimrFTR5KEsALjsad0QkAywYs/AWh9NQIeGtSVHC8BINe+dzxt1jS21vqW5xbIjG5lrCm+AjigsQ0dwMIimqWthJG1q6kU8PGBb8+1xGBj2XlRRWBxAKC8ZCCFZo/fXHRblQhQaHGLY
#yG0rvAE2lJV3tIeppoGeVg2BOgeYhUUdNHnHvfE5ugd7aPY556pjEE+SK3BoyqKuKyBc8MIyNWX0nI7TlelGarxkDljfMeerEtuyhoxQ0QqwoORoFW81BS6nmkx5KcDFqah3I3MxHbuswcFIocoBcNysM9RYX1XxBFsOwGNACiLH0XqqfJs7aqd85iAJ6+HQLLHBk+5LUHWcHsbE6vUNlwjrzS3CUtorYpgKYIFpyb23vhTgjCEjRNVQDjVpUFgeuCzLIPcgmcealkiv3SwsLkPJPFV+JDZHL+0b3AnOGY8HYZo+Vr7bj15SnxdBZVPbggw9KUJehYZ4UUdhOex1FpYjrdek
#Axv9CFx5yQ1xnjSadnvleRO8dYNxzkLFSt/vB68IVCL02RArEQuuzkN3DbU4Css3whHlBzL4kpZeUQgOVBTwNGyPJ98zPqCHpwsy32yyoSin8BBwVFGci7AKu+99m2kTNNEQ1YqGtr5m0eOLsDgA6yTF4txT7Jrq4Kw7CMtPwlKeoeeoiie4CIsPBDyJwgooYxrzu5ifhPVgyiyx0dsa3r6dtX4MK+49UFhQEk6l7yhnEtgABeW5tYKx1udERXewPHTZ4MvSg5AD4YJazbh2FhTl3IhJWJIIJoB1fqRmpKxgdaip4BqLFHYKmXY9AB7CIj3hOR0hThQJ2H3jFRGC+XyKsCCP
#jnKGMd1j6RqcWyIsxaGgOW01BbUfRuy8cWzSW7/rABosrjx2npMB4sAor7CQmCMsMQmLRWF5iSVbmE+pwhKmY+AQKxgm4ogBBspZNElsaeCc99OVMZDT3lBu+SSsugg1EQU1FeNV1LIU4Eoq+HAiLCUmARWM8xHTAA2Jzc1TwjnC4ipaEpWu2ImwsK8chVXtlRQn+VWZhPUwfp8lNhDW6d32o75mXc1J5MHCcjAOFvAzjM5pOyWng5g1GIcYTGvcmLgLZnDGgY2F4kbHOriAHt2yD14DbwH0YLDE4CJBccAK+tBXbBSxU5vxsNNzP3bpFXuIzc8i0bFY3MCgrZm6w5xhgC6H
#2HjHcA0mVsHD1tjjwLCrw6kfGrLT6ZtYT+Myn2XcW56OncuCO1yQSDztqb3pokzXwNr5mnjneursMMIyICznYO5vasCauDkc1nbqUs+Zy5nFbBcHi41Oiz6M1lgzj/mYH+skHsSPssQGwjp9ePTUWkem1EfnZXUvYTmAZbNslzUua5aDp4XXe6poBXPOAvz/uG2IglXtVaPr/dtPAE62AKCmVlsiwTq7bvz8GPCoXZ34kljvr6/J+rzKuiENrCuuWbd3Jv/8tU7/n/N4/DxLbPaK5MVcS2r9rRSXCOsNgsLaHF2XjXVvYWsFbgMAHFJLcD8Uqqq6ZJL3id9kiY2EtUjr9AeX
#k3c3PEthTQ+Sr/CwZX/gfjAgfVfZ+8WYJTYQ1s3aV8ft27PC5ygsa61bYbftz72bD7bzxMX8NEtsGGEd77cfI6xjgPU8p4SJxLPlV1li6ynhsr3l0dF7CuvNRBJW4qXTZYlHF9bNzc1RV0dvLeuTnEumhElYicSPs8RGwrq5bWaI61WslYSVSNyXPEs8Oh+vIqxlb/WDq1NhrUWVhJVIrGizxLZTwuPkb6Wr5eb7PYWV7mElEjpLbBlh3aznhKc/Z6aEt9oqCSuRcI5lia0jrIXbJ4SfJGElEvfk11liuwhr5azlTvv6+YZPkrASifvw1yzxFBHW+qH3Y7B1fkq4llV6Divx
#4vlJltgqwkJjRWmdibOWSGsmCSuRuJtfZInNIiwEXbXi9EXJR3elCCuRuJvfZomN+HgtrGV3UdWpu1KElUjcjckS20ZYUVLTcj7CmhMf3fXOvjuFZc222CfsLL2OM3EbPEts/RzWylbn/mb4UGHZcRy2ZRytWzDbd5aUlVhTZxtznX3AXN8dYa18dbP2FfJYEdb4FLgDZhg3Z0gvqEq8Tb/9r/TuAya7vijCwtXKV48ZYaFCntAhenwCtEskTiGbC2v3QXN93wjr6Krzz5G+F8IyTxjODdqd8u0JLvES+WW2NR90gLXb3TfCwu25J0iRuyOsN2tev379woT17Tdf/33h62+S
#sV4iv8tuJQnr0SKsFavYahVhJWG9Q1jf/vvPrz5bePXlP5OxXh42u50krMeLsBaWBxvi5rtfr5oirOEuYf3nb396dcJfvknfHPHi+Fl2O0lYZ7hCTpKXRVjLtHA1H8QFV5dGWMi7hWXy+jRtjF5SWh+2J3lLzvcSll5tcc+YOblGm3XhBfNuYWGA9eWrLw58/vkXr744hFjgvXcXOQuwzmnqLOk7v54Zn2ZPwT0s8O7s3bPhihUFP0lfEmGhrfBz/v9z4vLRnS8ZPfLfdwlrGMbuisbNjO6bptMH4VS1wY1W1awwPWDebIem1d9HWHLQsXavltpaNs0oaz2u0bJuD82Uw9vN
#5v0dwvrXZ4uw/vDVV3989dnXs7BG2UoDzh2lZZd1XNZr66AeuxLmA7iqNRyyF+yhoKmssymCez4M2ZNwl5iu9uTqfIGrjOyeC1dlzXlV7Y5cFGFFZUWOQdbq3wlRWGdtdZGwtPkfe2fwIjuOHvCAwOAMRRZMwJCIgMhB5PRAk5MOiSBBCQhmQZBcBDkkEDME4uvgQw7L7tsN8/DOwrCXCTQhLIK95KY/ICCSo64r2IsIq7N5DHso6JVd5dfVpqrr9Zvqqnrd+rn6sySriqagfnySZdtFCoCKqTDVm5rQWjrrUnnUknE+NHhT7yEhfGyxnnFvvN98QJBN3AjNTeGwsJxA1hmn
#4aw7QxBFraLeOD8ncM6NgSGKtbWpQSOzTbe895oHI/RYnDr6h4X1+ubzz3++FVZYi5rTuh3CsB7CWpr1WEgHUrRiHTelFO7igLVRY/9NeoZNKlu5OZxem/ePwSE/pGJ+uOq1AMuzUGwBtVKqAsUSQATYdoB7jkJ1LSnW+I8mOAPFzPEM63CKtcyyEgeE9e1jhdUpTkoAKiqa3iZ03YbQV73unGmN1mOmo1sc+sYaz+jaj06TOnIerFLGul42PSLdJilqvfF94w5nWF4g6zVU3myqhPrgvKLeNlI708je6b7trO1rF61xvWydRuN+zMkapUWtTG+cVio19q0yh4T1k9dv3vzw
#5h8/+ftv3gmLq9t1X9u1Vf2ga2EGo/QQY9s4CduQuuimG6K2c4wD6aONQ6fcMNhGEzPEwGHXu8GYweq1VqlFq35wOMQu+qbNKdZVwMvzUMw0qKhXAJQFKKaweZWAcFCCUQiMg/HYVC7GphQAlONb0uviAFGDFFeymHl0hjXlWPtXjqZwKmE5AWaK1lnjJQ7GBColDbo2nEWKqWyJrZUzrq2EdU5Qji3ngTJGXAMZbSBSziY0bWNP+weEZYLAGqpg7ISGxhnjJQ1s/NCGcmjaiozKw7h3rsMCK4Nsm/aNw4RKVvEe6R4ygpysOCJuv7C+/PnNT17f/PMnn/3n6zthicGvSWOJ
#JG1XEd0TibsBU9bwSvgYPZNYrRERUGwjNj1ey9TsDeSsskP0tFZM3BJ8y9T4fu2YRG3AkfCAObM5x7oC/q18cpbCwgAUgClVjwEBxuUKpwJWvCHpCOxaJmogMeCwkoqBWioBagU4K7gSxcUR1SRRuSPP4xnWUlh7nvm1sw7roKwedZbQC1CAkbJ1o0848cZ4xiULGhoueuiCbxFWYdRbh2Cva9nWjRBd1TRVi5toI1PbIaGhkurDQ8KEiQI0YdZlB83YTTJdqbZWQXewaaF3Y0dW80BIx5BBFtOOEoWDdz0OBhkqYsCNwtFAvV9YN3/9Fzc3n3/y2S9ev9kR1jqsacOp5uiW
#6FvMNGUNWQ+DIdOoLxiO16i9tSiOEUaie+rrpocNV7cR2iGsNb3tSSDYE4uFJmztDWURU7E2tV7HzBXw++WTsxwSNgoCIgvcFBXADZASwLZalbgtYVuOLmNA0KLjQK0UKhQuqqJBlSQKkAasiksDOAYpQpHizKMyrNlYiT0L3tPrVMKynm/zq6nJKxisDaiRLJhRWC2NxrcraNwomBAk6mrOeDrSpL3okd49y+gM0848ICzjNCbEurla9966INn0oVpgUTct2fwnwdQNIZwpjQyijLVcBONb7AzSuHOBSTVKVbu9wvrZv37vb7743me/+OGbHWHJ5CaoKRW8HUg/IMa55ipZ
#rCdDjIPGgpIB2yEgR0yKnuiemVpwYYkehrFt6OjgqVJSsgA5F7rHErMIq3RcY5Ivwb4CSHkuihlQkLbijVSyIEI1QCJAGdgMCZsKFGMNccw45lUnZYNXXLR41SWZraSsQXFhQKUgAFWLHzuHtRTWUlYnz7CMa6fB9WpugNQYgbyCrllZzk3VGd0QVZvp1KBtoIZd6D0Tuja+d5jZzjHu7BZ/ZFmDhipyZN1sS9ibTis6mktb2PpJWKlfL7WBDafBaA0t4dGYBmqtO2gMMhzbHvaSHhbWlzdf/PHkq11h8cESumZ8HewaN2si1y6OCZ3TKKTjgt0KvIZiLeeIdU8i1Gs7cDp0
#KzsKC4VBVKZfqfEjXGTiltGIu1pHN6A2Dwkvzj+UZ6PYAMoKAEEZA8WYXsEGCASITDXCwWoSFmOjmSqmUNmuUl1hIEklBU9l2FaXNxaUCSZLUMw8MsOaU6z995k5nbC8ANME4bzQQBOISmoNgRQbIYJCSHY0cmKtayBCrU+RuHREQsScxojYrhbu/ZY19FAFEwQys8A4RKhrWFAQUSshxW3L/PRvIMidIQi1hliNEW69QKhxBPdEW4qQDJJ7jfWBSffX33zx+c3rNzvCGlSNsYiDpwh366buPEZYr2WqDQT7OBhMGBswxdhsIzOarTuEqfcEcWKHGAMhsUfRQZ36Y2INIlRE
#MnTYEMzzpPvF+Z/yDCyEtVJCNFXVcI7rhskWSAxKJTgiAqxGHQHcEiBagPUKMMVEySXtcK1Aw6BgslQ1x1hcUlugqOsSYDUb64MyrN15rE8fnWFNLceFRQDuGgjk3JT2mkjnjLMjzpppN8ax0aWW6dB278zc5z2E5bgKxpogpH+XkRnr5g9zU3liKm/jXEt9p9JcP7wO60dpWcOXP/sm+WoW1oYQN3NVcUhbGN4Vxqa4KUVs4jBsY2JuHsK2nrpuSe+fj077GHJ+dXn+pDwfxTtjYbwCm1jjugZ1qhUYl6saFHDqhhCoarCCqTMkEJQY1lWZ9qhK3QAs66q68MhwSlywBHP9
#aIZ1OMX69IMzrLcjDwnLOtl456xodwXgn+zSHLeNM8aegKWwfvX1V9Mq9zcTX/30f0dhzco6BtZDGGOWz0fJ35ZnZOfHDuYdGMO2tpFAsahMneduYFPb7C8PqObSBwprzrNS/IBJ97dHhTUv9PRTnDFXfS3hEWElfvnjr376jn//r/+Pj0D7Kebp84+SH5THyNcSPsiHzmEtjZVek6pm3ktYb48La8Z8RBc/HxfWb/776x//aMvXv3zc/WWGGPPFgR8tf1AeIQvrKIeFBfEM3CushbMSC2Edu4Tw7eSs53a3hqPCSvz6VzO/jvnuMi8GWu4jC+s0wkLkDrQQ1mLi/Ziwkp+y
#sHbJNxx9iTTlPrKwTiOsFdnl8JDw8cI6PocVjD0DZ7yne35sTib+X3lGXt493SuyS1rWcEhZu75KhePCOn6WMLqnNNYy5wn2yTE2Zl46qDwvq6oAz5aielhYh4aEc1hmWAtfPVZY0VnztFh3xqcg5mfmZOL3y3NTwfrZAqvyqLCOjAoPCGufpX6bwi75UfWZ585/lOdnVT9bVuURYR311VTPwspk9vKH5dl5xvPu5YLjwpqVtcyxPs3CymTikr8sM6fn8cKatsXM+3FhfZuFlXlR/EuZuYywjs9iHRdWIgsr84LwZeYqhHVv7einWViZzD5wmbkKYS0GhX+++cvCymR2kGXm
#uoQ1bccyrJksrMyLQpeZqxHW4Tms/UtFx5CFlXlJ1GXmaoS1c45wp/GwsN6+p7BC5rTkb/hS3zArM9cjrMUFhVM4gbCczZyYEHcJNnNiXLyHtxv+qcycntV3HhJuwvh3AmFZ6zOnxdm4i3U+c1ruGytYP+GKzFNwVFjHJ7F2ir/34D3cjwor2OAzpyU4H+9wLn/DpybYcO8b9hN/WmSehNWHCms21d32nYXlc4J1epyLd7icYJ0e6+Md1k98v8g8DeWHC2veTpZhuSysLKyPjz3C0kXm6oS1zaru9llY10gW1gWEVReZ6xTWzpaFdZVkYZ1fWKzIXKGwFmcKJ2HtlVUW1iGy
#sJ4BdimstshcUFivXh1fPJq2kSys6yML6+zCKjIXF9a9v30nCbOwrpQsrHML68+KzKWFtVTWwldPKaz8G8vCum4Wwvq7InNpYaVtLOwbEs5hM4f17cmFFYch+kwW1vVyX1h5RcNFhfVqYlbUq822WNfwlMKKHeddNlYW1hVzX1h/tP/39YyfDDFzNcKaDLUrqlRKr90x4VMJK9AVxisa/JPx7H/BDwrLvSOr7DTC+qviHmCXInOuDOvVPVFtK8lTTyssF0Vlh8FWIroDmvmuKgvPPnt7SFhhuCO+IImfjqWwfrAqdgG0uYNdhbE+dm++V4Y1u2o5Lpx99WQZVt0Ozg1tvfBS
#iHPhd+ydQYjdxhnHDx+oHoxoQIWKEAWsBCqoCSFKeoigrnpRoAIX5pCLckqhIhSiWwi65JSryKEX0zgYlqLgi0nAgoAJgSBSnzyuMSzjZQ9z+c6TSw+CqWakefueu37eNbt09+37r97MaGa+Yfng/fjPPPFey/ha2elCHD7SVKsL7I+XfvGN0RpgiS6NFyrFohsFF+J4n33s870Ny9uLAeuXK8CCWjatVSMby4oTNVx2raOtDEHiwtPR54lizwOW1YJVh8ki64SBJXqv5Yzxxu+XTBdxiZcxoe+whgT58yTqgAS1WKxQksi2ZQKd4Ad68v2Dh3fvPnx8b5dvitYAi/lRllq5
#FKdB0aeeSzLkK8L1eb736P7d73Yf/MAvoJaAlZBlYEEsXTgQwQSm/qCRckgP4wSAjcQQxtpjQ7YeJhDzoQ9hvvErKYd8TQSUKoCDu1//jrz13lvw2yvnhljPB5Y1VBZWuraXPXk/JWAJvx+kHDofxQIxKSRZCIlgjDPRRaVg8y7GnsOY2miqREeCKnB7YVeNAGqcZmIKnTgI2Lt/8/Ht27e+eHT77sZ4hWcDCytfLjQUIc4BIURZFONqXsu0P8gt0w3zmrR/7+vdnTt/v/X4qx83Jm8vAqySrAIrb4Fk7aScQFMAMVSRqi56CkEVrnIC3CIF00iUqkCvoBRdyxLwVRujIFOY
#h6opuvLZEcQAiyyiP3z3ykfX/3Ht1U8vnxdiHcVhva1fM7Mstew5lnVY0xf4rcHV8YElWObEaZKksZMxYYGVQStFAB2iQCEG5BpmukCJUxP1EFpXwLCGWhXQinnV1omdFNnYQhy0wxprOQ3ufX1v/9/7u58/eHjjMd8QrQNWIJgVWmBhA6lE5GKRV5TIZeAisukhEz2kZ6DJt9HN+08e7T/4nP+0wy+eFsD6F/lfYKWyoLSktMAcGgpEMyNX2l0RoCqCxY5OlxCpwgJLShcc6FFRIPMcWNTLXkxFUChvCktVDo7hkZ1pA+Y747B0bQRXPnYuX4Lrf4X3r20MsDSkZk7Z4k37
#pzFlL60TBlYUZEk8Ksn8eAlYNccYuiqo44wFReOXKLqA8jwIkk5wUYZ+0oQ5ch4nwjgsJ25JKISY95TQhi7jHOvIpwl02MTBvGN8dOPhE87vfM35rZ82xSqsdVhiMUtaYIkWQoZsHKxQdCFFGvhJHznEz5CNOS44FmEdBxTzIG4FN8b0q7Hc3flm/7FO4EXTAljhIcAqa4gTfZXVwmGlqgQgUAwKW+JXjFECIYvLKkElWQAGWKVKAaKxouD4NW8jcKo66voUgLYukKacGBWoKlANWM7VpgVTBAQ163MCEYuqClzaMwqlimpWzI7svT+BA69+9hq89eHGAMs6rMNkkaVL47DW
#oOrYwBLM66SUiBJl67Flh9USD3PwIekhYxAKpNCUTppAyEUKQeI3AWHYQI5Mh+TgxIw10+rC17EVitohSeCQvnX8PCpxeuPt8r27t8bW7e8uKrB0Bj3KsIVIYAF1DkkWdzkhSSlCJ4shH8YJsQdhEEPA+bQjHDF1+86eBv0ev2iywMrJ4cBqOmg7qA6ARXrFEgdSphoKNRatKiFWQnVRq/rSn4AV8x6gFomiEEikvQqBKV6hiqFRHpChny1WpYaKkHBCUKt4ajadgrIxohW0UxRSxVVLetU2DEqFDbNG7oN3wfnVZ28AvPKJc070HGBZg2V3hYvC4srCyuiEgeU3gjFExkTj
#LwHLDxynkhQizltIB22SAl/0OMgE+gYSlEwUUA3ZdKCOJfEhHyqocNrxUNVDghhBJ0UArBoHhyWnsPP9Pt+7szGHWM/ZEtpZWFpgcVG44Dcyhg5DH0OnHySXgYdDCZXE0JUZ0KEBjw3xlOH970ZgPb55f29M3gU8xJqB9SV5BrAc82eBZYhVDKr1gKoQHG8cRA6R4i6BUFFrlcJc+URR3VMrDzxVg4ZWpEpzT2Q/zcwGrjI9f+IXHVTnzxEVeADu0EOqeheotmwulCoHb+gXwILffDQ2Xv7k0jmxWEc5dNea6DSXq/vD03NYreCCUsFXgRXFWSuQapfUQiorKHvIZZ8FngM9
#hQYZF72TSC9CvYxGWAJFbt5cDFOIkoS4PXdD7GUKHQvBo1zryYObjzl/+FAfZv2wKW+8tQ4LJc4yh+4WXoyCL2ooGeSyJBA1QgRujym4DgHCMmiwgxgxh9YA68edsXzwaCy+un9hHZb3LGBlub40sCiQecSrVA1UTbs2qTSw8vkMi0zAijyVJ8rX/VzJYVAdcOmAr+plh2UiGpWUyp0Nl1uq1mFjhFQthDWXSgMrBWgH4pDpDIugMLPN0dWlVy6Zw6xzouc7rPm8amKTvSyuVi3WKQCrd93+KWC1EgVbAAuZGxfaDDi0iTWwasmRY+LVUCIzG8IWRQKQolnAcwLf96EUboBc
#anuGVQQZci3tEnZGu7B7Y2PeeOseawj8KLQihQUWCjEk0KCn8ypkl7ukxcDTqS+bumlwBpawwHry8MajJ7tf3N3jDzbnw4rjAusARkC5v/eEPHtL2LTLDsucfovBAMsfWBoiQqQyIBAdOCztXvseYg0sGUZR6ANbApYzA6tQPpBGqQLsytArrzcRXqD6JBoYpCrRwNJMWwXWtQ8ArvzzFYA/vn9ODNZRDt2Nv3raYFlkrUDrNBxWVT3tsBrB+AJYGWLq+hH2JBpYAH0LYSfqDmsn8Ni014FUiAqgkDqshkxybCGSMZRYEdI3zSCcyV7sf3Nnn9+/z/d/2NmYs+M1wJK8oAvV
#0n5KmLZ94zmdzIkfIauYolDKgHSighRl20gDLCcWOLlWbUjHI7+fHvD9b7/dFGN6XGD9jRwCrGggtIb507kSZAKmO6WemygGVCUQqwxCxWdghaoCYoGVKpVCrLOveRP5wFADq4Ji7M9Upxcbawp6ZgwmjPpeNMg5wk3MAt0ErEyVhMRQaGAJPv0nL336Mrz0xmX4xcevbQywrs6nWEYLSM0tU75zWg7Lbw85w0qhQc6XHJZoHChRxOD6PrSSguM6reAhZDgFjSMuJCGUgnOMTbgIoW1dIEEArASfOCVyrd2d+0/29vjjnY0xWM8GluiiMD5QFFDkBlgADjhUiM6FCnng+BD2
#mAEkMgXimUP3WrYQWYel99I7j/jeVF08aWBxsgwsKyglym6SlLKCqTdXo2QEkVLM50r2UszAcoUaQpiB5UrpGmB5vZJSRcAlMQ4rGNTA1OSwSKvHKmaIBakaNSRzROhKJXtzhqVRWathENZhOUbw7nVzwHbt+nnh1dE/JdSlZdQKsk7zDEuikWw8Zntr2gtdN7QTvKf1eFMWerTM24Yyji0dOzXYWrEIoY3s8pJzPZeb6LzFrqD9GMHKnLbIZ+2aYnMedF8DrJ7mK6rmfLUFLTrkHAOPc9HSvORCp7cROpO1zmcn+qISoqG9mNO2cXk7HrBeXwWWFUR5lhuNdQy2O8yyxAUH
#wjwBL8vcJAUvDzRx/PHO1LkPEMcwNjTAkjwbh5PUAZJFYGals11zYj0WzKuHWZ544AAxEWZikoyjPkz/jD8WLjhp4kyCy6a67JwbPRdY9hTLNCyrlneFp/UpIReJG85yU1z0SrFUmwLNIEohpBmQyETnRIsQlFIwIadZOEWbHh1hhjf450XXbQlXZfMlUKLgDCvIkel02vRy++CoaZoG30oDi5LDgeXAslZ7p3p+2QdB7SxdrXbDotPGLS22FAerEaZeGlwsMmtqnBt/daQt4bLL0nqWw7LA+s/JAMuYJmpkzJEVs/VBsShto/cdYg2WncBs00bbiM3+apU1wGKrWunHyoNg
#Tudqkm3ytt/rsABWS5aA9YIia/qPGb5+9Jx/L9fRtoTWZelqCVurhuudEwcWylnIjyeWpt0Gu6YTAdZ6iTbJt79rf0Rg+cvA2ur/DCxDK1st7NXyeZbViQPrxb9dbqN3eacKLCsht/u9o6n/A9kCa9SZAdaMKlOvEkr3TvUJPtZwfG1/uuLowNqm8MT1F7IFltaZAZbmlK1XPZaF1sJhzZxawtX2Z77W6EwDa6ujiZEtsIzOBrCualTp4m3LrUOebtClBZbRFlhnRltgnbJe3wJr0tkA1kgr665sscoqe78F1tnUFlinqz87W2BNOivA0rpqSGWvpSextg7rrGsLrFPVl84W
#WLPOErAMpg777lHb0uXxgPXzzz9vgbUF1nmXvwWW1VkB1tU3/8ve+btIbkNxPCAwTHHVNANhirgyYTsvaaYSBNS4E4QU/gNUqkvA7ZHchcxp7yCkDGmCyiON/4HDhFQnuCZoQ4rXvNpFqikiydbYc8PCzLI+ZnP+ri3rl5/N0+6Hh2f8NnBqCLLCwSnGWlEzsC5RM7CmFE1mYEVdCrC8rq8GVMXH7qE+fGQ4R1iXqRlYE0omM7AGXQqwunwNEVcBTlfDk6s5wrpszcCaUMkMrJEuBVhR1+MIK2ZvCD+x+OQ0VAXNwLJ2Btbj1uczsMa6DGBdxQ8K97zaB1xRsfbQwIJB84s2
#kwDr73+i/jf5vz6gvkpmYI11GcByugrb+CHWEFdFZIXtYYEFtdprfpV5EmC9fRP1x7sZWWdKJzOwDnQxwPK63kdYw8HL1aaKsCqp9pKVnfXQwPrr9U/PnvZ6+cubmVjn6dMZWIe6IGBdjZ5hDceBVKH3fWD963VvYIGqcKRKgXW6X/aqj/md6ruBdfv7s5uRXv55e5KH5zxYnb5MZmAd6oKA5XQUYQ1fcp8mwpIWLPSy4JqdsA2pYxDsXhDLI4G9nyAUh2efn3IFjloT6nxgvfv15Tbqx+3Ni/ivGPv8Y2ijjj2MEHc4Wod763w7GO4A7YFCe3p9m5wELOKUnCpyTnfUnfbJ
#8ZmPK7novYEVdRWpFcl13jOsiKvTgGUkjGWlsUElY9yAzRQa04UDyCoIJcbYoB+BeuOPYR+lI43D/diobvopQDUYyCWabkZ/gKYoGujPGKaHVjQ92AfJcDAOisKUAdr5wLp9u32x7fX81fbmu9cBWNBwxoTFOmsGR20a68saeg+LBkAqgErTcu8koP0KmOHa8RAdPDg/rsnIndFVrMJhUfryIM9sXPlMI0/LPJ4fdqgy6NrDtabQ4jRgUV5mpzKCqIwsjjKCLggfW1i8VyVLLcgdf9pErMmRuXH9EWYfPQdYHaLGuArbKMKaHlhmRflmpVA2gC36eMu2G7lrLeYCbYiATMtU
#a9wo6NRYPwsQW1eBECOFYcAhTjNtIX0HQNfnykwhQlUjYteDYSLkjOUBQljTXbi29ZYhjIO/FcF3povDcCfCXOxbKoPz0gpOD6wftlE/f/P85mkHLFTLgmepMdIEfwT/pY0rbVoDdMFXxhFWOWImtPbOxeDZXKINp/jNYO9P6/tCOOaXoOXCewiD54I5r2Ah2tnlAv1Z/cLF0gkwLiJAs2mtNGbdNNLa/a+CLHa1jPbcvMkSEebJKcAiT0AUmMes7a4ccrn7Y1dN4li2JN2YUxxzLbkhSWwdlh5nZRnN+yIoTF9UCdGpr48vspZkmClXJDm6rzDqt8uMxc4A1vF3G66jQvPD
#ACtt2h1fe2AJKrFiRdNuSu5L0dauBRbkKq9aSUvUmUFJBWopmJFUASjKoVrmSkleaABRg7WgVlmlJVeasRqcSW4zDbxRdS0l0/4kESaa1KgMqKsauiyMvzbIqrA1K6VGd3FTp2uB2lXAcF5s0FoIs6AseI51weoziDU9sFyE9f3W7b998dmrAVhp69hDQVrDmQZBS2uzivlSY+Vbpi3zVq1S06wbpY2saAWgmchlWxdMoahRqrZSTbcc3oyooREgqdSrTKKi3BpRUa2pBH+PJRXQjOygCX1Yuz6JboQJv1C1lFT7KUUNbgWaqmFLXlcWJCu9o03j/N+4tmClRakKbvzkCUKs
#r5MTgVWvSCnIuuRPSJ6V2bJkDiWs3JA8JYQuF7wM0MhTXiwcsJZ5LlKSZrRcErIROSGrclNtyH/snTGoJDl6xw2Chgo6cW9QHK7AwoEwg/dAibECuw6MEgUGpUqcKbPSRQd2YHvg2LHOC2aTM84WObOdCAwOjEHYjizsrBYcKFGsSxvGn6pfTfVOu2e7Z7qHN3v9nx61Svr0Se+reb/5ql49dRukGdpRAmVHMThARHOYoY8BYyL7TiiCOkbU0OsZcLKonWVyhEUcJgFXcmeK6Mi8GipEMQO0L+tqdgMihEMv2yJMniWxLnusYX1bLwhBV9/DAlx9KLAGl6c4JOwl1SoLPdI9
#w5qRSk0iWtAMABpYMNRSFXFRzBLjOjn2XPTJETNy37MgdorTGnBs3wd+oF7tuFdKwIBBiUg8HcGh30reT7ZXvPO5ZW7bPmQSoMoHHSXMXQlWfhCyMxNRggaKbSBasEKZHliBNcMKWR2JxiRjKd0zA9ZX37z68uU3v/fZF8fAgiGGxGGiXNkoDBF1YBrzgqOlhomSIGJZcuos2TOZtlzugh+k2NoIoeg9k7Vne6KJFBC2TLh0VOwV00SrgKmbz0LecdEz1dvmThisZz8+ND8G2pwwgw1brnoTt6MaVEnFzufDgckQZK8i9mqnLa4CKzGfjoliC8ecaMraP4uBp0GLcPOgh82F
#wOqSYAFvHZMWRcuzG5NAzrI4jh4NsTNi9FvAUfDMW+RJX4XKG15HExA3xNNtEmJPUYewpJHuqh6nERU9Jj5EJrYIQeh7PYneQ1vrEQWmocAannnn/Zg5snz0HVjGUQxyAtIzbZFLfJwayFB0PPu2LivGgFRuK2mcNZ8ssBYt0Fo/v/70Htb9geVnYBEvcag5GT5UqvYFB2ZVr8Qu5FSZ3ROqKAl4wkwR5nBNfdxjz7Ea+9bNx33CSfKawGUd9WtJ92Uyso/E7UumWJRCrce1Yj82966koqkfmaXt6sbTmiPMXYh+Lcb9nhoNk2+T4q/FoPhgcNmrdknYrHDAaW9JxuK6G8L3
#vyT8+k/+8KuX3/z+Zz/9xZdHwJpStiTiTFkqORjK6uD3ASccGVFsaIzHljkhBd8zBWTbUy3EvmIn+X4vuWWBsgDIk7lFgI5pb0ilTg++VK5eM6zGIQ1pj83rUdQ0Za8xbw1Ug8tKdJnmNhGGvNes9RjSgEWezkfjJCkTCRFXT9IQasnJ8L5C/C0F+zoNianXlqRelTzdWsPFwJpslUgkLsvOE2Ql4noICOHQxQ64WwQvpAGLom3sLGl9cRgt2qU+mjForhFyDIGrgUWxTVvE3CbtEHV4IvMloZbISDQ6hKjfxB55hpRELbmb3QrdJskEgUu+QRjstlQn5Dja+L45DmR2MNsV
#rBTCsfVI/UMAVkPWeg9r4dbHzLBwKHuNC3HVYBGwkkNlpuYGLEmMsmBWqK1YaO09SYPUOhhaAomF+JFpZTMFYIlSRsVcaQQpTO/lWCIRqo9glzPdyQpeHCAHe2YrTFemjN1+LzpfYYSl1be5wVcdRa3MKJjcZMFfj9QoBzNWzUrKYCWww7k6UpIY7DXEuj+w/uovfvQ7//iTz3769ctXR8DKeT+OCaeiBmOwYaziWANOJNJRK9cQLxidLKW2MhUJBFxz1YIkZK2KTZRrwXlNvKXDOctBF2JoAw6DAfvZSyRpDp4sMA/08jYhm/1QDW2CGiICKdWwiHO1DVimnQ/HTK1cBJwn
#HPyQPQl4ymU+HUWOe0uhK2ccRlMNqXHE/tbE4ptLgbWNuz530tORdB4jzRFX2CPUR6jbnkQ20pZhQV8XtwAshzZhGDXaxSGKcdwqgZBhqEPSUS92ACHqOihxQIP1HToAC9wahLDvwg5ZgpQAl7uAkMOIa5zoYZKdijvs0BC4iMhS1IUZWId1jQonWMxGiR8YsJZnSOFtIdU1v0v44RmW9rK3BTsfNNZ4kn2lOEhcqXFDCC5PqVBeOEsuBFzYmFw0pATcgKVJ9K62bl6y61mJKk0JjIoYq+uD2U4jDSYShzk4bMAanMRBb31OZaTesq0K05RhqnnuQkw1vbdb4wcfbJVkMjgE
#lwYVMC2pzFYTFoGSySba8omLdf9Lwi+//uo3f/QbXwCvjoDVOzcOKeBoEx8Fy5TWnkfGyhAlSc7PV9GI1dQPUwMWToVoM3jTORjrsa6sT7qz2SYiy5TADdvLnarO2z5zlsGL96kNs/uWYRXG85xhVapmP6ZAn5wGETsdsE4QcywbsEg7H3rwFoI9uIShzA4XMnqnINC7onCycMyjIJXpvYHDhHWZbqo/3VwOrDQgZXHqe4ICRkY0skx8ZzTCFbCUyJZ0YBfMVjvkG7BQxGCzm7ZGbciWTgOpFLjkxSbJro67wFEVOy+3uE/DAViWoz6z3gkUd8iRpwwrkcYibroJt0nQjnSB
#9dNuDBuR57QtjPPcpK1r1JsJFoO0QDghr3bp0wbWi7V2yKoOzDq5h3VvYE2MEObLxIPG1GVOxFikoNRXYasiZL45a7HOI6E+8imNhAUnSuQxc18EoaZYbLQqqWC1N7Q0/GBtZMkSizFOnIyJh0S8dF6UCQZxLIkDu8QJ1YHwDMvgNMLcPAuX2ziqqyZElUh5aatoyYSQYJjGZuUJlWIaCb8OV/e/h/Xyqz/7yRe/ePlqBVYOhBCeSuCTwCxGSrksXEBQIOaZE2rzBKKmQGsp0iQ+FWGqwIK7FgSdixmLpymx+evNHI8xh10opgXfE1kEeJl4ytxXpVsaShlXiafFj4U2R0au
#A+ZYFo85ERk8uXY+XJHgJ2dBAg9hzIHnCJGdwIZPkXIPx4yMoQpbHY8UyHdjbS8HVqd3qLM75t2I1IAERVS01EhBn6EIEe9ls3PamR2SQy8RUj3laKu3nfGmRyJIiYE/2BvFdkF5ibZBeoUG50cEQ/mIRPPkvECd2oITNLLWIXwPdZiPei/geGfbXNruwIdC4BSxQNCmrYtTRMS8GMQZ6jUaYLbxkwTWixen97AOGdahmOsLtj4GsJZHDaZcSm5Hrdaq+ekIlOceKJ76MrTCa7UHh2lOupQpB/vcfILmcjYGh4dBsezDEPN0MMiHKVoF1HymvM+Dy4vr4zWB1qNWfVaPNbTn
#sL589c1XX75agXUc4UPoljC3lvVLaG/QtgQJyiPDvBhDcXiripWUjyK0DGtxX8Jz8AZa2oojFY48zst5XU/itJym5SQv8c9H/yCg3lpvq9/dXAosEJr/IlCrtvJwtHTN1eX5g+W11BFaLOC9aQit3IaDxdLxdLR6WDs263yrv6Zl9lZ+d5XoqfqDeKxh0XIPa022bn4PazLTd4G19qS3q2lpOmpOp8arPbyK6ed7u0vD0n/iqlhMB13m+lIcz5oDoYOA/hNPi9V69JweHJ3+++9+/gr0cuYVwOuf/vc0Buv610gvRudCfmqQMh9CPmO4uD0NYEuzYP3Z46X/nNYQr8u8l/54
#cwGwrhTyBHUXmA0epgNgfYIPfJ7RvTKsNbtqrzW5OlQvzLAAV5cDK1tXjuRsnm6qHHy50NS7+E7T4EKZnqvOA2v6h5/9/Fj/ecfffvYxv9fiw1P5fPRvm5sDC7TrLrR7Kn91dVGG9eJMhrV+HvQFGRbg6gpggYz1b2RNmm6snC+2LPl7+p/x5jfvANb//P1f/+WfP+lnf/PP3073U87vOW4un1N48V2AhS63+wH8PuCq2wPrlFXrxeD6A8P5dWtgTd6+kZ8eulCXA+vb6d//ZdG//tdjd5lLJDZv9Nit4S09C2CdEguall+EXnOsazKsx46jd9b1O46Cvp0e+n65zQNYZ/Us
#gAVwOqf1LtaPr8qwHnu631ePPd3vp19/AOu8ngWwVmK1yjG/1gxrfl3wU8IHsN7SA1ifmNjmAazzehbAenHmrvv6SdDr59c/gPUM9QDW7aQ3VwOre+gDdTWw4M9CrLN7Y0H1kWE9Tz2AdTP9x+YiYH3iO+Q9N3Xd+wBr1fE+MyuxWsL1ANZz1ANYN9NvXQ8s9NAH6ypgHd+7Ok2w2l33i550/2WD1eOm+9t6AOtT0h9trgVW9wDWDbTprgDW559/3lKsM7fd1wdIDzoPrKbrgfV4qOGuwHpE+Br97eZ6YG3QQx8XWC9APz69LlwuB1/MtFqeer8xsPIU3+hZPez8SeldwMop
#LkoPZn2P+gew3tbzBFZDVStOtneHxgVWh7fbAit7cyT/+H66ObCyM0eKjwi/S3+weQDrbT1PYB3Sq3dnWK28cYaVg0n5jZIJ+YqP8rzS9MN8pbOH6SxEvsd/Otebbgis7I43xAg63iCO6Uz9zrr/lGZzB2A9eHaXDGv5s2qpw/59C6zemWH98n2AZWLJb1SSWdpLyen4g1RbfS2PbJaD+tSx9h7Vp6sEQ09VvmtS13o9477U6Yzq+hWdKtdSADG3ANbpjmPF27zG5HSS00WV0srjETkf25R3UuUul6Aw/Z20eT9gPVj18YEFXFoY1eh1emG47vD+axfg6kM38Atu3sxFrteI
#Rbd6nstjm4OyG5eOpcGsx2E60dnvtJyzU/mkOal0bBTkeiDD/w8efWbn0Rxlmt/luuRj16ORkwWunNF1wMrBAv5WRZPXLV1imk6kQz72W6xejpcRMSq/2qgzF5m1rSJ7sHxX8K+iWlkCG+5ErN/+MGBtt63o0JF6vENsix66a4YF5anWLOsjACsNmA4sZeYO/52XnCozFUqqS4KWpieblAsMwDJMuRFtmntzlaxCz9wQaVqyptlbe+Ukcxv6NGT2Ob9bs7fjU8/cdDCPOJa5Ulpb9uzgEswS8+AB6nPnrDw7Gkya64cJ59bD8iKLs5PRHgbmtR/aiXAsc1FTzvPwDwWWKfkU
#WMXi/2Pv6kElV7KzoaGhwROYTgSmMBQOKtmoJjBUJDAIgwKDEgdKnClUaKjAgR/e54dnatjwJd5gg1o2WfxgC5wtXgqc7XGwYGoXByc5qWtTwbiO+upq7u135+7M7Z69742+Vqur6vzU0enhm9OSrgqBzEAczzoJIUpHN4Egv6lvCU4D0hKKllANjaUbGyIZbg5i2QhPBC8sYqNER2veiVuJlbub7411yQ951kGCG6+46HFjSSl2J99ZW+LWxdHtn0JY+904FWoazFpXVb5g78Ruw8UJi+9rOG2n9zkeO+l+WcIKGZQhAAo2IDiP2YyB9wNh6S062hAGCzSIgPN4ABcwkQ99
#TehtwgjeKyDv4FRvRIqBq4VROCDupgilxVbADmoTEyQCG1g/lo8AGCOo4AJBjC7hrJvQu0iRo0uIzmFRCi4x2JiwUZASawEEjosnSxFsnI2T8wlgMUyLPKGtHEJu2syiVHZwPcLSQ+YDpGATsi5Yj8qRtxFLO+A8O7A8JMh1k/1BUxQhJeBjZYOoAiWONHCqMQA6X8Q0aGmzlXR67PScJ/IWEDgD5MQYKZSuB4yhVSGdXFI8eQ2zHpwys6TRVTZwPzFhWY/pwvD7JxLWQAMvfsN11YFHDtCUimvnhDiWjhRcfomKiUwcXrDWZ34D14s9J+nw0RUW4y5frc2Xa4X1aQjLI4UK
#lLdKtVQb2U5G1aKZ9EC1Vh2xjmOdNCqjgzmY2GjVZq1NNeZWGFHnvnSoE2p02Gk1EKDTRoZRE0pbv9BxKGpjVlrLRlcjT9P5quqsyqPUBlLR1zVIn5uGhNGVRWmUarTwQbLL0Sldo/SgtNI0VrUwyJwjjeiieNGWdquVHUyOIgxK9VC8CAcSQrEIekStimF/KyfA5qCcpKbNjdYNNcWcrkdYo1e6pkEZDUwKUuuovFdGhiIwUGsV+nrqpW4QaJS5MwpGlZVzVS01hmJQxai0Mkk6qvqsbLFhLoGsx6ltM+mRgAapa2yklj6JWonYHvibNQqaOqtOHhuOqGpEPXvVRtlZL/WG
#kvQInMaxPZhWISlrLBqjekqXxZ8/lbBs42smrC7YKEu/cacnuVuLcjfY0O6sG1HvujjCsKudHT/vc1x1U5LUy4+8SrjcOrp+nC1d/ykrLI8pyqhCYyZMAIPIup5iBcaOIoxVwEUnyD6qLoo8iGCPoNq3nQkCprqGagzCdjIjouynxABQnWXCciApVn6ygmT/Vuu3vc7zNF37tiiIsfQSFWO6IayjnQaFlZ1E87ZuQKIYptyojEnGps5ZDbbCxDGhHKdQwWAmSKx1IqSomwlDmbHTSaJpSzzKdaYY9sNJ3k7MdiAAJDWdE95VTozT1X4SJtK2l5miGKLsCUh1c1AIUGISlEPl
#MnUNl7LMZxyjM7ZpJlVCSyRC3U7hmMrRkxzbLhzboHwVcmKgGqemJdQDJRAu4yhxajWVDOouy0iij6pFVdfTUE/AhEXh4HPxaqBV6egmNYyGOKVzGjGp8umDzNp1KvYVpIvir/dPJqy6wt2oKzjsGl/6/bDbl1doeH3lw97AznW71vI6qeOwR32M5vM+Ld+VzNQf+ZNwOe3+wL0Nf4QKK3uByoERNtVai2wsofLGdsLoOmIC6ZC88JXRevSCWh4HbXNvRkPUN4Elvm0yAHqlPAJaXVdMWKRckGgVAcpYTJpuGgzxNNg2k9VRImAqaESPMuS2QQkYVCptw5UDSHRKhVSLgWQw
#FnPbWpNBWkpRJSDlek2Q0EkFfV0EPmrpg8JiB8zEmIpOPRJ1zTDLg5IOmRbCTFhDid5EJ3XE6xAWQeZyVYz+aLS2ZVgB84x3qhYtlSOnURjsGqczJwNId7p0tc3Kn3KoHZKKmo++c6br6q7JvahhJaxM2hIWDzEXWeJjB6pblGH+doap30HuDUGi0eSgAItXpXUbVSLTj4ZQegROYwAZctP1zaRcLY1uIF0S/7B/OmG1u6HvtbK88E0ZbO3MR17wMoWDtcDLnxrLyzLXfUWjs3L3eaN15ikn3VfKeuiJyZ+wwspBdFk5nEY5yMlWXGH5Khk7qCnDqkPCTwmdoJ7HSY25176C
#og4CJiAmrARpagxLSzHVekHx6KLAWLni/bTQ5zTUlqehtp5OFVaElCCHKko7qbnCajVKn/UwE1ZxWRvKrgIZi29SYzED6SihHCYv0kxYrFUcZ3/0OHUqHv3U1EmibjNwhaWL4TAuckkrYTmZmWknw/FfnLAwVjb7KqSy8yJOPEaqzzGpoIa3usEcqkBZDUMNpRGZsIYXdQlUAROWQpLOtJM7psZklCMqCU1lkbIc6ERYeZTkJfAxuQyjgNzUKCHXLYmAwk1Fout66k1mwtI5SEDpTfuWUix6pp8zF/CURhSRnFI+a9eaiSBdFIcLEFazOzhSVamgWlf6Ryrlw5EJqx1U2KnE
#y5/W9ljkdjjAcffZ33K6F7z/2AqLqersdvfzn4Uv/+QBrrooYQklO0Tle6m6KJWWuZZG9JMZSUvVUlE66dAglIpepmR4XNs86NwIo5rcCWVwJqxUKzUSUC+MaLOWdeVIyTgILV0xmbjCqkEqLZI7dk7nUagaEo1SN9RXxYiEVtIn5bOZCUuxSzuUKVF5UKpMNxpK0hGglVoOuTMEKZmihUqaKrZSDbHSSkWQEKTSXJqUbo3A8sByTBglE1bb5lqoJmml3TUqrERDpUSfB6ka6oXSAQE9B6U8J6mzRRB16fc157FFdnUYCEVNpL3VyFWqULWIoJRsMBs99UcMSuuAPLG2hLWc
#2YuGoogNuwfFhJWN8CN/b6UpbaxqfKfCilKpkfVMR3Nm8JRGMsJlpYk0Z1R1lC6IH+yfTlhjs9uJt2rXRucrHpIxeLdzYtcM++BsnCsstxtg9MOuBWe3Gx6ecKf7ei/W6VWwDNx94MxlCSudERYjeg9UPhL4gAgeYmn7SCkCovfv6lD0EdnpPB4hlTaGUPQpeMAIsy7bJh6HiMURADul6IBdsleICH41BV/0EniPsxEkAA9YJLNusZhdsvwUUiCel32l2Zi7p4nZj2eLouMV+IQ8S/IBF0NMPDHLZwveABA5+sDm1yCsOW10OkBu8ignBiOcjtf7UwQQWQ6JEfkN/IabRPgE
#NwfBDR5lm8RgRTylffaAFDwuGUw+8qwpcDYw+qLDxoswrHoAsKYRJj2s/wYuiL/bP5WwlgteL0rvKG6G9lV1KCMsOVSHF1xS7Q9Fcdf1u/1RfOZXCZ9EWOufEy6UdVZjLRcLr11hMbhdmsgt7p5e3J2Fqw5/3oyvcm4utoiLbsEyzs3V+Wp1a7raLUa4KjHw5HKdehUu3XXixTEGmWju3p9m8bfGsUSPV7lxdI0Ml+aankWwHtUiXt7LtkZ6At5trz1EPM/2Mhtvd73emWANlkKtV5ULIuyfTlgr9meNu+K+6VL1eZ9uv0yFtV4l5O0BXJaw0AbCW1AYv99/mxuHdGk8/qc5
#QHiL7Nx3OMPo23iV8MUFCetx6L6tdhueSFgLTz1YYfH4S35dlLDiEOAWYfi+P0yA0nXwMGGhHyPcwo/f6Yf7YcZ0BTT7W2xPazjD8ySsU4HF2wrurK2Hb2v4/ccTVsJox1vY7ztfJUhXwCOPlwnjCvud5qsr5e8f95+WsPb7jeIu8pOQ9+++zvCSxy5JWPdORmyPl7s8Ya1Z3RL8AP50v1VY78GzJCwusFae4vf5X0JzdfUIYW3PdP9jYHum+5PwV/s72J7pfg/PkrBmxuKPswuFZ3i5Edbzw0ZYH42/39/DtmrOt+FZrZqz8NV6pXDZGO+tsJiuNsJ6LzbCes74z/19bOsS
#3sUzXJdwqbBui6vTxiN3T79vhPVMsRHWx+Iv9mfYVn7+9Njvn1Bh3aWtGRthPW9shPWR+Jv9xxHWhkvjKRXWy5Wx7t3acE5Yv98I6xFshPV88U/7jbCeIz6wwlr3/HleYT1OVv+3YiOsjbCeLf5sI6xniT+8wlqvFa53tzOW3uUJ63fvIG24NGFtGX4PzH4jrGeJD6iw1kdj3TaYs65WYf3PL7/52Q2++eVv0oZLE9Zv//s/fr5k+N9/lTasGPYbYT1PfHCFtWzzg7B+cEXC+s1PX3/1xT/P+OKr1z/ZGOvShPXbX3/95kvOMOP1q2/ShgX/td8I65nigyusl+utDS+veQ7r
#d7/46s3rNyeUxle/uPubBc/aiOkMiGft96k8qnwWwgcCn+Do8hXWz15xbpcMv/rVmmH49gzfHfjQQ8DzEfxWCX3IN7XaXBB/uRHWc8WHVFh3C6zCXbxxlXWVCuunb169fnXCD1+/fvWTdAIREqXkIS3AEJf9+i8bid8x4KrF7TNgPBtmex59BBzCGZCQPswEl9FzXJOw+Afh129e3eBff1j+S/jmf9MMQiRM4M/iDrfWEJbW2n8ErPNQlj3cIUN7J/lIpz3G90yCztPJiDh4Sk/C3+43wnqueJSw7lEWd+cya35d8yrh118ufPUvP/7R6y//LZ1gpFIjJWkJ0gzIZiSArIeb
#EWp7oqEmGtte8xiwFjVNntt3QYPJ98bQ+7waPggQHuFssFYtPlwKyHDfBNy5o09EWL/+8pavfvTjV2+++PlMWBiUUtplL2JatHGOe42erMJ3XaEr/fc/OgHY5m6WQ24NsWYUAVxaQK0YEdbuoKDsnUy9WuOHe877aggeudn8P3tX0CpJjpwNCYULU2AozCbjkWF0sS5eltGcrMNaxqDD6rQ62Af9gMQYJm9rI1/H7Tf0a/U8MA1mbGaGpZHxxTfBnJdk8U17WFhy5qSLzvI1oR2hqux679Uu071bszvb86KroqRQRCgUor4OJfkqGR1mP/8m9B+bB8D6xtJXAtbZofCEVIhc
#a+PygPWfR8B6/OTZD350swJWImMc9qak9sTfuQCvwtWcixiOpUGxrBS+S1WopoZC0NKqYHvO+fBq9g2wmpeX/uaqTE2r4YHPbbR1gDVDmGhG9VWIslS1yNSlCO3V6Yk3wMJmwUEk6AS6Ojp4KmuNg3wNCuTNAnsXBKwP1wL22T/94OrpvxwAq3gSgtn7fCvDMwUnOR2ix6Q5XnM5LbF6Bu1U1v5xOaB5ygDo5Pm00FzlUFM6ZrIEVlvzgI51NcIh0w0lFdHFNaJ1gnQrOcy9kLhrRfLoQmBlPrlojfMNwYFfns4/eQCsby69ZoXV2Ht3Kqz3Xq/CQnplwLp6dP346rM/f/uD
#py8Bi4ZSHckqTIKaohlzVShBx8qHOkCvpBzJNDE6FhKcLlIzPpWRCqarY0xmYxcr62AiB5WEgBU4E7FEQdWsGItuvzdON+lUFJojFimqSuBU11EKZkqWXsWsQX0CuzxJavAbPArPk8FaDl15MOcHTn1GwGomQ84G52HUzGzHo4oFpXVUigzgJQ+M2jLDzAmcy+JgsDhwkSTV5YKA9QSq16vrRzcffOfdZ2uFVTzNedF8lrOHDM2S8ZgZLjRTiJNCD6slTeWccKwlJdBqJCZZDFkqkdtyrK1RZKsEdSVyJjgikmWYdUnlsO+H0Q6QNRlUZFsph5JEzFlvScDcp1kpgYBFeSqe
#0ehV26MklcwKy+wgqK0jY7LYDVV9r3OqQi41QVKntn3ggifLWGg7iJ+4IaEi92VoA2f0V5sHwPrm0utcw/re+U8lr40VsFaougxgPf7440dXz7/71s2z45FwfZAqmVhQMofZJ0sXztLQZzEGGkeC5QpzozQqkmJFJWpmeupdJHruxySUY1X0RQ7cppAbYBGTFCvUTH7ys+ZYmQ28EAvSSuTMVU3VsDkkNiTqhn1wJHs608nQ6CduZjYoAcEgYJG9WpQtCc96Bs2ToZXyZMkMRKE3+T5YMIwhhj46GhONhoE0DvtD/NlH38+aTS4xNflAQyCRjlNqs1wWsD65eXRz89a7n13f
#AiyIwLGJzHRIeFaTsvaqZWiyHPJTUvG7caJmdrMShZjoPR/JFCHJva57Peu2HKNr6IsmSdPC9CwpYq2fxr4IAUsTphoVSHGYSWCW1RGLsEjGRIYkeenVhEWrEnYRlsWRVwrpSHszK8hNH7meA0yauCrUZqEwdROlYxlpnJoLzP/A0oB+YW8VP24I48nS2IcYzwHrHzYXBayu617XYbcyMO1W0TmdhKj4baHXqrAQnU5l1gpcXx9gXb/zw+efvPvWzc2jW4Dl5xxJYsERlcooGal8rIUG4WzPWR9zqlqrIXArFiMqDYuRg6xVGydqDjQxL8XIJ0ssnjgGGWjJMxsZHmIGSemi
#9GIlHlISAeX2cDywkylCcvoBuoV5YyqNzJc89Yz32kMwec6eTjPTPGQskySjGTXaA1lzK7Fo4q5UZYSrcwlS7ENkOYGCL1XaUSwzjegGR1goBQ+MdcBpvaFDdRRmuSBgXT17/8/e/+zm7XefXz2+BVhgMrJEZ4MZspKISqcyUYyTcMoyHglLHUS1gojAcCn7flosJlkXMlXmcDlW10CKMkuggeXiGWbFSd4HOsGy5LAYWWnQptCEhzg6SVvbpTI8ceJ8sTTA8qx1RhFpzhDIXJkvVVhHdAEXBUJg46IMGOMW9kNkdTy68IsknBEcsZKywkJJNHHclqDoWOYz2lwUsLpdvzsh
#y6thy/bIOkY2fBWd00nYcfqtQazXuobV0AklJ+j6OgHr6uMf/tHff//tJzePrk+ARaelSlGZq0UxR5IjVdhlJpNwlrdvJOIGCzOjA2INC1WrkS+LMJ7WxdEq+TAymevMZUHAmsi8ROpJrtWwYukizQsrI8lLoJm7eniaZ7XEk4hHFFmKFSIgEA1LmUjIKdWiaU7F8qXmrVoQCGkeaKFuAUdsWCYSD4Bll4UPwqKhSyQEWufmqPJxkHWiMedIAnhlbqmRpFoHlhPMkJhaYJaLXsN6/Oz73/nnd7772dXj2xVWrZlaSHSdmTa8al5JWFpJKUxzURwti9KWFcMjLQgZXC0Wk6wL
#ncphOUa+iH1RpnoaSVpGhqUZiVgthiVXMbwwcjFSxIyAVatWfGo7HDwtOB+LGQFLVk5NJXEUiaRaJpYK4FOFSbIUI6sLvEEg7QKhTeWFY4EuGGGgmfkqJcacCu4tO2wI2k9kghbWwneJXRSwOjPFgHiyAlVHxLHR3S6lkK+SbmBdJyvg3Ki200Gl6Lu6qN05slpY1W27bvXwRoPX6xwJV8S68+NYd4+ESJersB49/9s/fueDm6vrW4DVC83YlKkftBKOWNFXQQwTlY+JKG0yIlZPcxGbqWKF5asWmUiz15VxrFOGLkwbW7URCgFLLIIZaqpg2lpqGa2m9wOvByl16CSVUWk2
#g0gl6M5pL0uik+u1iopaGSEYnvFAIg0XVMW5DMRyUiizFOalhsFcCFhgIllGQ0eV3vrUq4lGR0CKB1jEtTwRrbZxBFlSVOsETnXSllsIgl/2ovvV87/+w7/8BBJ8C7D2SlFZIk3acGPpQEUl3BBbyOSIUSPizlZpMuEYw7yZwDJRiUjTm0yn4khb5N6IPVZYnmRBDaU55UCM3CUDbrImARe8U5jJqdcpbnVJrYYuHDcq0wNgiWXYpUziyKqkWk80lRHc8GyMlJkKQ8dKx8WQMaciuSYGkpoEuLCF+uqJ1hZGIFpGC2WG6oVBOCopy4b7JZbZXBKwOpo23X7j9aY9axCGd9pv
#m82+h+ILwYXsOuj2MAoDaN453nVjUl03qG1sbkTyzQh9NN5tyb4LFCx3IG9WfQ9jHZZdb/R1tK8GrDunwvV9/5lfK2D93yvRK9/W8OjjH31w8/h6BSykQesx53mcvDapjNqN2Xlj5+xCidqEBljO5RwGeLs8TsU7GBm8L8lqX+ZpSHmIYDqALqrkQbsyNw5vl2czxlUK5qABatpMebYwd+uOIeOQ1xZ8gSMMBr1NRrvqdUQVDI0PBsLgFvgMNKYSUBPc2TnocYzF6enoCCdKY8KYwHSCkQGDGgs49ThLabNcErCAPn7/2fXjW4CVJ6sxS2mcMUPZGgdJdBBGW3BLQ45u1JCB
#AcaAa58wyDkZp3SBFZSAeckOM+BDmcZ5tsY79O7XpWXQxiy3TKbsTCrUl5YkTHTLfWoWLiePOsc9mcHbIV8OWE5WB1CN4G/MLfoxo7d8cDG1rYu4Ny1aPoBaAT6gpbufzbC5LGD1WXSdqLMkwYctgbzFOoCcTwPEm8Zu73wg2zjE2Mmh20Z8KiHrO+pZ3JwAyzMvuj4OYdo33u9ccBu267p+2ndWad0ZHyTzHc9g+yaXWK8CWOd3NiC789yv90B04Qrr03YL1g18mxCwPvz0KC61FvyYc63YK2UuwKGZUZQPStDPh3fjKdeSYWi1ReVm1FRas/HmD9TKKkVFbB9dowj9oLh5
#rk3vGMxBDSdDFXSVqV9gkDngSMBRs3E0bmEcI5+b56bXRlK55bycZrkcYH30FDP87LpRu62hUV2zBFPezfC8ZjiDIB/HkONQncYUeg+SdZFtOOdjipHfNsEs5zWTmAbDm0aTrPOtG4SvfJrr5ea3cI9e6nGgqZ227xDzOjUNS0mF+eXo7B796WUBC8AnRdqNAsunoPrad3IEOEFcIQvZzPth3Bi/KbSLXIzddjqc8jqru8C68QBYHYmdcl1fSGeHXQVu+bSeBr3spp1VNO3pTOLW1F6ZB8ACVLr7OlVYX9uR8H+e4n1YCFdIT//79A283Uhr8/R5Tvf0gKXWuT96Ulj7JzqN
#3JemdC+Ck7usQk7APfB7jtJJ7TzydOZ8DflygDX//FMErDXDT598fgSsdCfDx85t0Sq4N5YkY2M5y9aZ3crvGmfLpnxb/YzO4jix8y1e+6to/WgbUpA3jXv0Nxugy15071TejrKjfsyKBOg2wBKAP2HbBeKjD2YftwBqK2AhzXGsw0vAMnWMdduDNXfIme+GJJsmACCFnpTZBb8bpTF6YN96wPre2Wv945wTbF26wvryp9dP1z8dgdaTn/5e/v7J6c8cf1f0qwHry8//9emTlxm+/vefzb8htZtCf23K5beRpXzi5/SPm82lj4Sk6xIdZBdF5zWCjXwJWIBSsXcK6ikELCd4
#6Prcd2gmAmU8vTwSTpKRoLZ53w12V/rODt1L1Z33AgCLg+ttJ5LeR/dG/5D8r3Mk/JVPgf6DVwCqV77T/Yuf/Pij473YH3704598MT/Qa9FXABbS563Gahn+t//634cMby8OWDT5OHaycD0NhwqLZHsLsEiffGA7aDrVTWEsBxQKsgMmLAAWKkfo8bjPzsdd3zgLbtx2bQqbN92gOx+97fYL79LwJhdYrwhYZ+UVcpTe+XdZwJq//MXPXtIvfi/rq8vS5QHry5+fMjw/ZPgvNhcGLCyAGNl0G9p3lOx32x4kPQW23XfY6beoAJ9QZe2gud8jZqJ8A5L9bgcj2EDZnvgd23XE
#74FvKd12xxn2zXiDEjCE9gNgnVdY7d346ccbLlthIX2x0sN//l8HYD1k+A793Qbo8tew1lvWsXVsI8fX2m/N7v/ZO3sQSYoojgcLA4cKygROMggddSh0InQgHRViRVZg0mBgUmFlIpUIKnKHZx8XHgdmR4v5VaYIUlxomZaHwUteXPHA2a+3P2bsO6eP7fFmb+u/va+rql/XLG/YH696Z191ziQ6Te7Y1NTfmn7GTuPN1H7tP/W+QIZ1eVw+wzoOrFjT/X9UrOk+X2bV6zz/l/DirYJwtC5WN1qzgDXlFZ3I7n9HYJ2jIrBmaruap1cErC7ves0/x35Es4E1qZR8sPNXn2VF
#YJ2hIrDmia1mK1ZreL7OC1iTFeG4FiQbl4RnqgisWdKrCKxroZkP3afE6pHV4SouCc9UEViz9GYE1vXQ/AxrxNUkwxqWhEdgFYF1qAisc9EHqwis66F5wJpSi0zf7nfSWRpYf/09KP7V/STAgj35G6zPVhFY10SzgDXFFTX7Dn0RtJYG1tM/n/ze6ckfkVinAJapetX2BhPrl9WpgHUr6spaPsNq1JjFgfX4wd1vOt198NhHLQ0sp3Q1SFU3l1jvnQZYdGl1EXUlUQyXyLDGo99etTFLAuvpr3fu7enOb0/7X0Dnj8lNnSa1BUjuBjzTeTGwQNU4CpSBl4jKvMhdj/h+tDoZ
#sC6irqyXA9YcYp0mw/p52EiVKqDc+6kbxtAXQBoEox19PPp/eeBQ/+pwqlHjtfG2qRD8EQF5nMlToRcCC6xCGOTRaPCksR7WqEmEgXyOCii+VxLgQQ88dq3D0Svp69WpgBXzq2VyrEWWhONBIlwtDKwf7wwbP9//Yaw4WjImHPi0wq4akkOmobXYdAYfm9Zw2Xfe5m1CoaCxVdnnWKAZ4zWOiQCoDKjTD0BR9VP2g00XMjW8UGe7q70rihIdchZo6BSJ3DLAMhphT1ZBO2wFY9KjSe1Ybyq3nqwB10Wm5kxBf5ls1ziIC1aMVTCE5cD0MT28lezYcw6qdG9SLIVPDDTDNoch
#9ihFcNMXn18/7J3TAStmWMsAa/klYWsWBFa/kSrp9sMvvhr3JdwUIt9UqCxcVggNPuRqFzxmEn0InQ8vnbIIXV1Ml3jfONxy4DDZ9OVIMU9KthHo2okax2B0V4i0q6uZaoS22VpKKiAHVAao35fddEGznUckV2xdA+MBsaoAsRtB8AtoaWCp5wELqzUXaeKcchDCZTwgsY0lWEDAlldbxnkoTHBIIac4j0VGW0ttueWsBN/O0voNE5LoDOQMmANeToQ02Hl6iqtR5Bg8CXecoXJ0o0naW1u/IFhwIQC1sXtTEOg64pwML1+dBlikmGG9AmAdJxaxirQ8sL5rePXto4/f/fL+
#3q45YSe2BCxZKNSM25CXgqwMpukB+bhnwStf6ZJZAMlk6r3HYl0i6G1mpIdKgcO83IV6XaMqJMoanDTag2IlOM5qaIEVamqCbawThUKxLow2aDirsFaqaNzAppvSKFlaXmiA5pLlfFdWpgJVMQlgmPjvJ9pnBqwkhJAVoLwTrAZZlN6nmpGtUVPPBZE9CyjXeRUUEw615rVuY18ypXz7zjReGX8W2tiZxkNwB6bxoSnAN5LN2UoPqi7XRY2SlR605tLzxrNizFBcrfKomXCU+XHBWmCVRWUTrIVvB5kpi0A/KRpeaKyVbJqqQiNBacHtscDL1cmAdfH2px9eRJ3TkvD9/QYB
#axar5gPr0f3vv330yRufP7y9ty8heLt1SS0yWQKXRbbLE5mnIVMulTwD8uFSQ+LFWmZpEInMNkAZFs8s5jy12zpklFjljQmZ1JnOJCt2MtNJ4EnJXS5kasFDWpktF9vabRnXFVdbLTfcpto2o5u6uiXYxnrv8u0/7J0xiCQ7escNguLGZqLCvMKgwIoEhw+DwIkSKzByoKwCO9BFlygwWJkxcujjvV1uV7MGZ+fjvcMYHZf42EBwcJhLBN7IMsZw6C0XKFH04IkLC96VqrunZ7Z3eu/d1vab3en/NCqV9Enq/jTz41NNdUm7nho9Kug8FMIKqWASrA5U9jpCLi/HEtNdunfA
#WvYlDDARLk0QGosKqUK8oGCIpqLEHCDxRQ/MS6gYrnwQblSMVIYVQnVkBuvZyg48lEikxIVBhViCUgRDTPN79kJj6VCqRJpeBIEUoZVCBZHEtEop8OJXWCSUC3Ywk73IMDAqdcARypJyQFxYySoVCgUzKhjM5chgoeNkYCFQUfwGYP139w6B9e2f/dO3wEZfI9rqmvVx8wcVub0lsG7HVftce60NrI//6h//5dO/+aPv/fjjV3d+jtiNyNccNYeVyKkgT40cpOh9TgkSOjZgsa8WtE1+WRJizZTHDlY+JhRTA1ZtwCJEEhJQodqRBH2tph/HXpeYsRNimriQdCo5WwXHuuzi
#Kfg0Cd5CEWRKrJpODqaarezNXFWqgCRWwSt0X3GhaNsTsb5HwEoxGxxQJjSW2YrQCpsPIwoUSwpzi2x4LyfsK7JTRVawqQTNoYdxMjhDJhGrMWVPB7c403HxlUURylwxkRSVZXhMPW4TMKEcYagZBjp+NZLZskQ9Dqn5FWe02TBC4zoJnlFkJFQPkaot0qNTqSP3vRgHVY0cjMG1Qs9kNagsvxdviG3RuwTWd/7jH74F3lpDD/a6fFCseltgHRJrn3sXEdYPv/PRp9+defX9mxup+jIpVLCtGgmP5Agr1TU3YI1YSxMXm6kklEZRPQoolLAAi2hHmPSwWCpZjalQWUsYPBZK
#2UIUSYbMlrlqqKQOKWXsmKx15ELUVDjRqJGuYMvHWiWzpCRsSiySThbHzKiGhsua6tiT1ICFfOWj5LWy9wpYOU+MRRSLhFojTWlFoXoUcSBMSdva1skPAbuCfKnYCFEtkgI5lKvBCUqpXF6sFFZIS52ZagSJHHrClbQ5FoU1ZR7liaiCYvN7QZ7JaWTVkIiFGqJqwGoTnlNzcpuJjHxVaIwQmgYsLpq3hV0mjDENjaElLf1YVIiuBduSjkh0pwHWoK3FmzBruACbTHeQbsQhddYysC1liS72XSsAFgIIMAMPSKsuCffH9lp/SfgXH3303ZlXN4AFlRsHU5B1XiGF0jhUgvyI
#KtEWem/zZtkYE0qCVw8zYYEvS0IsJ9wXh1Kmg8stwmJeQz4xGq2r6nKsGlfMvPHQBBMbsKwZrIXGDsY4JOMwFqgzNnOpm0txyUiXWBQKFqUEte/1XGU8HwUsgjVgMe56a3v5Hi0JB2sZjB4FEzkTNBNSBx4oLTCMOFrXaCOchAmPmRGvYOZ8WmYiIeEJqlhE42erUXpGArTBVCYng6KJSI1k6aIylgnJg7aXqkDVZmnElc7AopPBDgbdRw2DQ4USv+wuOGg3NGDZ2TBg1+scS5sYL3mGOpgIje+NJiVBP6LAhkrwnMnpiP6tOw2wUOaQIrDIweMrOuSA1gMJZmvm8TazA5bv
#OgfBw9GaS8J9iNWItT6wHn3619/79Pu3NlKlGFNXEvcKEZs5FqyMghBXhakSY9WAxfyc8qRkCSwFiiVPKRWhq5bVsVRGVFJqB0x0mc0xsTkQVywvgWFeDMZiNsjcbrrMCmNrEWO6jsgJW+dzVa0oiS+ApMzzWDTirL0H4pSamNSy8FCkrBIJ8v5EWNljjHksnieBaAiE8LFwgVlM3GeOickxO4pJC3HNXEBdlapEjgXPHhOBc6CY+tnKEMx80RiPddTV8kibW3nzdsy+dVzVxmfIxtamzGZqrI4XgQQLqfk1R97GTkUjJlRmcUTUhxaGhRxb59aM1WLMc/O/bZPCfKJE8EIp
#Je4osP74RMDyrEHnUjkFxOQxkG7sAHNSQkBaMDWM0owA0GamONAcgIuMgHC641NAtIVnAgI0AovkZHumPuzLWC0KBZf9GsDac+vwX4YrA6vdh/Xoxz/8+MktYJXtHp4pl5LbWcu1bN6ezdomeWu3K83bkkqWgOe6pjXfVC/W22TWboDFYjNKq70edrFYOkgtvzVoGEibJM3GMU0F6pKO697ch7X38O5T772wc9V2D9i8qckx57QxiXUStOysyr5tbtYtu+9iV9nS/RzuLcsNv6Z9b2lziHlXmHOeT5rp5uT6fS5LwqO8+svuNMDq4yWYTwd8YUUXKJCyMxwliCcEE4aR9hMf
#AgSOtBhqAFqAC2ApNZ3UF5F1uCcRGAKoBxYOEYHBgg9aVM680nA9YO0CrJuvlYHV7nSf9fGjJ4ue/mRfE1/Nxna8Swd1AdPrmnizk/0h3jHWHYpHTFrUgfh9AD5Awb+8DyuYkvJOqQSTty1e+dRxl94+Hn70mDnGyOcUX2l7UweVS/rqHMaD9KDysGjfRcvGQtXxhfjfdacCVlqA1TEZFXAQRKujHAUABokRAKYvQwdG0bvZtnP9BliO6KC9Bx4DJE0GmgDqWmvfgUsHPmyx8UJjsCKwGqAObyBdE1gvf/H42dVej3/+Mq2kaNMp+ZG99SV9Mzr+5Wftyw0Zl99+MGvT/fhG
#UlOI6ai6UwELeN6ApTTQCngIArnogRJzORIKAKF61wFoxtkKLBEWBwClzvKL/mK26SNECRgKmAN2AVb/gQNr2UoWdCeIsH6zErCanj/75J+3+uTZ87SeToyPXHL6hnQUWDlo666lzRrvspR0f5TTUeHTAQsVxRRSBicFnLkYHREDKlxUdJkECxD62UjnSwA6YDDQjspEAAtUYBDRkIisQETiPXAIBNlhAz5wdZcrXHQ/gqw7/0v45V364osv3gCs9OKXv9jpRTrr99DxCCtHZ3ay/v5ERqfR2J0OWKAf5dhfjIJgMEgEmOIXAClsCBhGCUFPQQdGPScdYBpgKUU/Z4kae0D7
#+UjoBeAjIe0MqQvFPuyL7hutuyQ8uOw+JysD6+Wvr3Xelvj30vmJo3fKdScC1l3qIUDpcn9+6RFYZCB4g9AHH2DNOkGE9XWBdX6m+7vW+Znud2o4JbBu3yq6ORucd3ipacnMKwE2urhY6mfdMN+ly/HyQT0FYs0IqyW77BlY91JnYL1WrDsBsP70Z3//cFZu9xxY5wjrPdEZWK+T7k4ArO7i238CzronwDq8dfQMrPuoM7Bep+6mzk8cvddaC1i3I6z2cwbWPdQZWK/Rn3U3dX7i6L3WWsBqxHrjNawvz8A6ojOwvhn9bXcG1vujVZeEe2K15A8OaHUG1jGdgfWNyHfvEljn
#NeG92jXntm5FWGsD62X6/2ul841YqwPrtoc/fzhb1cLuVZ03Ur3PWglYf/7qdayVgfXyxU9/9GyrH/30xcP5ezodsP7rJ/+68/Bnz//3oXiYd+8UWGdirY2rNYC1p9bRLz+/BbA+f/Hs6dUPtrp6+uwVYsX0lorp1IprNY7rAOvlLx9fPb328OPP/u/IiF973Ph1Gpx0pWq6dwuss9bVasA6vPB+AKwv3wZYz6+ePnm6Ucv85xZYuZQcb+9m2vK3Sg6+hXtYkff1h43frMM+3qwD6zcOn3NLlky5Oew6wPrVv181B289fPX05y9vejjXg7d+4LL98dA1d1W9rryWdDr94RlY
#77PeAliHtzasuiT87MlOP3j05Onjz9JG3lpfUhpdTlsV1fJZ7UvyfHb4yLwN1rQqLe9VvlETbfgdiZXzPmvbGIcqr2uQU5Thzk61za8bJ7QWvmX8GK9rvMprAOvz/3l2tfPwo0dPrj55/utNA2dtKDmMN2zlb9m7mhBJkuu8UFB4EI3HlGATobBRXPwGg30I0MFxWNJg0kYJBuXBlxQ+rA+JLps3IdKHBXs0Ows9OR4wDWZAwyKGELpYEijAB4MvgX180smEhQ7vEuc4J7Tei8rtmt5G6p+ZHmmgX2VFRbzfeA/641V2ZSaWMdDBLY2urGjwFC9QGFbRVdLFpqcL1ZU63gaZ
#7R1gvct0GWA94NdVe6w3C1j//smTFa+evXj1nu7aKItkZ6L9fUIx2zHzaIaEa6/Vu9z1SYSxDELkmUMx921CSmnSFGkVUjBGz2vrxR/ETDkSraOwyzSmccq4Wi19zfOiUczYjpLEycITF0SYplGWocuofY5Fae+g+NhrJtNnniKtfBIQTphGTTQd+eS0s0hrw5UnSKKJ9LkyL24EWJ8cr/To+fPjp//yHwWwyB0BqDZ5i7K34py0lxDa01lzRGu9McGYhHtIR4ROyxymdJbSWZuYKJd0hUQdc2PcXpAc1261SLGThOV9FnUVHUYp+/XoH7Z3gPVO0+9vh1Xu6V7+mj760++c
#HADLZwSbEJOfPOHsKNvRyzgk4hXrBN1hxBiQFSjOLgpRrx2G4FjAljhDio5Yg12mwZzWXRiItWieYwiEPqYwhbAfkXgkHnyEJlBkvzE5XwBLvAUxY3nw8z5OcrJE5yhaGyS4cgH8HAiDdwknl6JHiSJ78ckO3lHxVPghBN2iJOtytxmWzmRc3SXvJkOJt5KCJ2m/PPHiRoBV7kFdHlX7939+Blhp1in5qk8YOYtAXpIFP/uE4BLKSso0hXpf72SmxDrJs2tfEo8pzDOI1ipCLyKU6pQCr+kyJTdhQt0VBJocteBimFjmgxvVhKUWbMvRxZ+I1pWMFNkZxuvQf23vAOvdpss7
#LD6uekXhewes4uM3I5XQlQDrRPDqu/f/8uTccwmTrxDcBNCm2up2sVCrZjFDqg10Cak/UlPXkrKmmiJnEShGCrCrnYauq3PLHzMkaL0xFlmGYCxNJmFEayDUfZ51GpXVmiZlQEVnLLgZTDPtVI/WwsBOrGqk2xJv0QAYGqtaWYSdxc6YOje6rnpXVR3FYI6s17wf75XpnDay6yGPOpco2QKr5p5djkn73DTjkZIGxnTZ1HYxPeok7ro8sD6woVW902k6QmcmMA3dELCenTw+fvjZt/7g705eASzEPADq2BkY0VjNe7K2GpL2wVgYBTsM2N0o9W4zTMxVrmmy1yVxyQlKh7WK
#ZqAE41zV2lAAAFdLZVKU2hntONeRYrDGOL1rgrV6SADWHpkZpBZJcfQxYdyLtOG9ZOCxlw3MFK9Bf3IHWO84XdphPXhw9RPv713lkpxrANajb588OvmnL3/w8vgLD1LVAXxjF4qIg8qmXkKFdhqVHytPmM102rRpNy2DcRXmKJRms4TdvLSNrzDFCep66TUHlf7H1Bq7NiH5yudkBbBIjcugEgzLVJFpsK47yJSb/rQxodNO4WLrjGlWmKi1OZueFUl5Z5a5ml3leIOTWtpukV4FMlbjqe3wyGfoF6x8PSwjR5l4FwtnMAIqxwZRAKtezCRg2FsPTqPyXqea3fF0XnpIbOVV
#AN/t5r7tTKabdVjHzz7+6PnDFx9+6ZsvH78CWDHSBEFH3S9iX5tcyV6jDo3l1AkTh0xK6j1VaKaEaGunc9e4aubcQSpXAKuIGrcCVkzKc6VisjW7S6V2nM1iRqljhSmNLMXYQlL9EoBiAe9cjVKpkksLWQ1cpaS7Zda+mnO8Dv3t9g6w3nG6/CuhnMa6Gl69ccB69tWv//jj9z94+eg8YGWnCGa0aoq1MSrbKRE4O3XKmjpQTGZc2pY0ktfUq2b/sJzJJK8xt+1oc0jzURUpNqqnSMxeRg2etWhQtQCW017MAQEpAGpjTBdrNeS6y0Zb0w02pUEAq6tzyHZIqW84QtTzDHmo
#rLG+YdxTiZETOThQ0D63TYCEOsRkpmbIBRbIA9vnGWYWsQxYjQFLGhly0NbZdJAEsLrsWCfSbIKABrima7u2Hsmq8WYd1uOT79z/xo8Frx4en+uwls6gjg7Ae2O1zRopyM4MWNNGzHWfsh2l3hbNxDqqzjBbVxKfQXKKAlgsqlVbAGvi6hDMAm8lXUmhtzl6nc0gufaqSVxVby0AaccpIxbASjpwdIxUROsKHEWNo7IYr07/vH3rgLU50PaO3tJJ9wfX7bCE3ghgffyVD/5Y8OocYGWvugwzMcgMepkq6bBcFe00wJIxxgJY+w6rNZRIjSEIYEEWwJIOKyScTKsJs688kVMh
#RaWTuE9ZjU299IrNlk4lPSxDlWA4JcQ8Vwwbp3W9JJoVZiOANSmk2JrMOitgaekAFhRsm5V0CCgokPZ/fQGIoMuhCnWzdKXDatViewGvapbGQ0/ScMEoqZDZMfbe67LTSdzpoOal1Yn35lScqga1QeR4eLOvhI+ff/jlv35f8OpVwKI0VXPQIS5N3dSnTemweiCNdXOaMGLifLGaRql3gpm5tWEFmzjxjJFz6vYd1mzbU1uHKsZqmoBIz43NSPsWlkNVIXdmAQEsTFTN7LE1p71OAlgKpTrQpmpcOkiYW3vaaemweh476fkow3We+PiHbx2wNvff/5zu30HWWzvp/uBKcPXm
#Oyz+Pvi1v3r5+PgcYCnQHRG4XkMXNBida21Vv9gxGQ1tipi6XTmHZUB7r6UJmClSUNYB5q7JrYZ+hmztpE3NPqlVRvd1NabowRjvlDE6DRWPNFbG6ugUwDxqaNK461ED9LlRFgSLSLyRAajTaAWwojKxVWBTU06FTbuWYkRtvLROrQCW00azTLFR7tk/7FuOPCijZ+ZYxVi2G0omR5jm7Zw8lA5LE0uNyRNrjgl3wwJ26Tnrm57DevTiw68IXjFgfW8PWOR2AHrMHrAGmCZlwWZteGcEPmiAQSALdK3GZDlyNjPr6DqFXZ+oUVBL5SyQwO08sqjJVtUMWIYIpggAvubsgfbn
#sMBJh4XkwNjgVT0zCwgcRaNDX9WqS4qjO0KSipmkQaoEYNSEvGbFq5LdvmXA2nzpb779+Nmennz0jft3iHXrgPXggTRYl9ItnMOSnzXILxpePD7/INXgHCb+iOg8EToMPHchxYBEzkUhcgExgHdI0TvyhoRZdCO/EwvYiDw6JxJhhExOwrNIvLI4xzgBJcJZi62nok3eU3S+TGJYjUtkInEfUKwLL6AEE71DcBQbKvul4LBEGSHtVRNzkhiImQuytVKS/XvV8S7yiDN7KCws+7rxfwkfnbyQR9UeOiwpgaNUIrpAVOIFdEg87lPfZ4BrvQOWUmTUgUrikofsWURJkiES7bU6
#5PxaGSbJRvzKXKYUXCmLsAhdMUcEdlqiFhE4XhHMPqRYBFelf9y+dcD65snD48/p4cm3tnd024AlcHUlevPnsH7wZP1Jo9CT4x+sbCKKyB8yk+X+RTJbWftPCjqkvX7wzF51zyzLcdAnjLRarvKu7dWQ+6ZXfWLhanZuQvGciawPEQ7TQ3A5zpkkjiKd3UFVxnNm8j6/9wvxKN4EsH7+b09LgR+XAj/99Ke/OlR4H3HNdf+6UOF1XHVmaBOeK82Z6MJu15WMX5ySHOfNUfsky9VUuxSR9Jz3jCvT/27fNmBtvvpdxqsDYn38tc2ev5GhHGXyWrS5ML2gsfntjHer7/vtgPVH
#DFjlhw1vv8P65U/4apGne+LJ8U+ve20uDniGcfH6RHPbTESOxxRvjSTKfDv+L7/4+YdPnpTarhX+71/GmxONHcXbIRzCq8uyojHEa5Le3pBuDlh/dvLo7FoCbmZffH1T2Ltqs92orepledTeHDDEV7M5mzfqoiuOVNeb8yzdbQ6Le5v6otkZ4/cPzy7vsP7iig0WH+8d4Or1O6yff//Jp99b6dMn37/+zQReEwco57SOt0fin+Kt0OUXP//Pvz795PMKHx//KL4WpRxvi9KF1Q0u/my3N6ebPzXnDLCeM2C9XAGrmRgmnKr6jSCOZ0zZiOD8M3IKVyYrb10V2cqWuXIHE2d4
#ck6RYxkBrHtnvlbAOrPvdptJzFaTvf297p54XT1AMWL6Yvi9wm3QzTusa3wllA7rgFavD1j//4uf/fCMfvaLa+NVxPh6hLiOt0a36P9ywJIbYvzkrMA/+s//e91At5fC+dWNos3b3wVgffZILoQtWPXBi4efHQBru5n1Zsd4Y7Tj0VYFuypQG22PGDEM3NtUVm821c6ojYHtlie7rdFsCfaI2QAbMYd5w+a7zebIqgnEixZnxtzbioOdH6p77FCY7MKqjWx4t1HsVpQhNpvRatiI3a5sD8yRIXt0j11IGB0GNl33serxSrNUHf2avasHkeS4wsEHjTtosGgZNbLb4E6uLzBn
#rjM3+OjAtEEdXYOjVl4Ygys7RF3gQOvxHqetY5MFccEhjCihxPaBCpwJRMcuBQLRd1ElnSiZWIH6dd9M7Y/QsNJqZnbV39zV1s+rVzsP9uPrmeI9hOTlAnaqsNxrI66SsAgvX6wx5++7asIivPjpRPgXOyKsxydPFwNf/f71B8cHa4UlgzjUcayRGaZaZLJRMXzkdJ1ZNtIPtZDxsKYbCM0M56aClrzl3OaoBZNgbdPVKFqmNYYtKgq04MsEPirJSzDOOfKWs9y2acXABi8ZWsF6MskktGR9Bg/VUobDMbZEKRoZwgPjIquXIqq4EGgMr6zO4bvfg07zS9u0HCpFofaLsF67
#7fjqiglrTpH8o2FOkXwBf/B2Q1gHJ3/7y7ODD++9/venj9ePhMXXSqllFCvoFGmLto4kh4+iRdgVcZs39WDYJgi6QNSoFTKFNodkqFhos8QmDUeq0cbINboq0lXF4JmUmIUBWTfevaUhL1DXUeuTocnQNBNhtQUqThJLRRANcuUNB+tymDEFECgfXpj1PuOAyMlO1mjUaFdGuigUQuPLFIXcL8K6nML63UxY+4eZsAb81dsVYT19+2dv/+feGw9HnXXmkTCOla8DhMrvOGcZERZDYhln9GyHQPsedMJyVA1SCRWDlSibpGs4C5oSiQq1h1gG45bBDvRIiICZpDANr2NFZxFh
#VamEF2lfxaj4RFgqQSHgeb6OILJhJiS3CcihjgIdeEwwGzTVirDE9HuIcDytbBC2wR4S1mu379x+9UXh7VlhXUvMhDXEwNsVYS0WH9x/4+6bD08WFz90jzV0gaqDzhEE8IiwQhMjBBMIfV0iNRDFSBQKOgEvUbHAhGRRIpkk09CmCFFLxMtk8B+iULHxEJKKisArNHVgY9QC2hGWTifCIh0ncmTKMzECf/x8izGYIDaIlgEjwipHwipQMyJOkyBExUhhiQp8zx4Jh4ujd+jfpLFmwrqGmAmr69KdERbpqvu33hnv5i5WH7oXDD5EHEmkrWISidYqJoXVALlRIvCFVlGklU7B
#MpQ1EjHYoyloa2k0p24skRnJBDmRkS81U6SQaq1y1EY35JYj6/OiRqGVCCFjlA18pBwiQc7hDeY2akhhjQeH8HyuBzPexqzlOqhLILcFfPAcVY1UIBtO8wc3gQoSIyXfL8IihTWKrPkzrOuKmbC62iPs6lrD4umHx8MPp7DcRg+jPbzQX63AD4cxAn8164wnjHvwLdtXJ9OAFmierP21V/+iN7dtNKGVcX9wesEZOzt3/Abs4B7W8H9gLSKtmbCuH2bCUh5hF4R16+CA7owuHk95XY/vwjsPuPb0DLD55rrrYtW4respOH/fCpztOWe4cJ6zc92N2LbCGiUW0dUPU1iOqGbC
#cpgJaxuIvDPYImH9/MHicLHC4cHDN/fs1vh1xEaFRcqKXtRsmbBeOtzwW0I7IayfSIQLb1eE5eHuweGzFQ4X92a+2tI9rPHBcOsK68tPn3/8Cs8//aKbceU33T//379XEf7vZ93NBPcIuyEsD7/+4/0V/vSbma+2qrDubFlhffHR0aN3/zHi3UdH/5oZ66oJ68X/33/yT4ow4ei9592NhEfYFWF5wJxydNsKy722SlgvP3l0OlvDo0/OPrPYC33rpqbRBpDFZsOzq+ePuAb4DoX18XtDaF0+jM9chM3FCJ+b6a/Fm++633rfE3NO9/3EJRQWdbaosD4a6hKv6uYduXxYfW+p
#GJ0ya0Or26l1M7bT52t4DtvOVuuc7G3rDC/ATuc4aDciB9fhj/Y78mG9/2RdqnZxKh9WbylURnUOypx/9+JU2E71zrLc7vFnbyasm4XLKKyJuzYQ1qbrDJfKODrh8NmxyziaJylVmkpEb6YJKqTaGyqkupqxUi+L8myub9ukmbaWemNNPNOnzWBPRSSc4TkY2ZlEW+MmEvVqRDtzcrDC3n79trGQ6lSq1hVS1WmaZnKp4nb9puwUBReLvoyFNeswjb11aF30dg7tzYR1w3CJbwk3PhoSYW2+f3WZuoSEx0cnbz04djnduWZh3ZupJHM/tMtcLK3tczZKA2IwqpFFBjTsJ5ZS
#sanyXtFqXS5Jp5mO2uVAWP3k65V8m1oaSKpwY/reybNEDZ1pYjh2ql9MfTs2tELr1Dg3u8PmMl8TFifvvHW4yuney1ipOpT2VIQ7ioIl8l4HwkzBplalNENdCua0wfbD9CrZaD9O7QK/nAnrpuEyCouaDQrrEnz11VebCeuQ8gl9cOtXB0/WhJWofiliW6o2T+q+SlOxzMs84cuMLdkwGgupRpyxrqhIVNXJWEi1pbpabWqNlWFYySKva77kaSKa4uucmSKpiGJ4mpZWF1VSWiq9GmQ6rdLc9KPjibCGE5m1NZVSYDaVg8PBi+rrb9g7Y1BJcvSOHwgKl01jQwUulpPNCgeK
#zrBKjAtsyhgKgwJzFTip0EFhDKvsDEoM9jKeYd5o9oFZWAZ8uxyDjkscnWADG8MiFkfWBgeHdnCgRKkrfjD+VNXd6n6zM32PfdOv523/eU+l+vTpq2oN7zdfdVfXR6keOqoVJWO0DWmDajnug79bHa78/BBuaPzo9z/YLaQawhVnvvWKEeHbtIiUU2oCMZET2POhK4kGk4oCmqakYHOcdLquOpcmuLZtYPVU6yIXruWkcf4O9JfFGVj3TYcyrBsR6wf/d7vAevzs2YOHz3/03uV+5WdvsaW6a4P2yqUypNSNdWiEJkZgBz50mDiPVe+aVtdW20QfVuGgWfQ+dE2QK+HZaGqp
#Td9xNoFJw4iupWXcrUaDRXRBEONq7sgAgSVO2CO2p1bVZsRGuXZkPPrgamXcYiBGE2UwEM+zXpcKPA8T626B9dPLB5eX733w+cUrhVSxJ6MzTvm2nerOdTQSOzDP0xoarJxyA/W1MlYS7XwciFeBN96kCaHiThBriJuawZWjo108PrL+oTgD697pJsACpf3jAevi/R8//+kH711ePtgBlvLBYEe1xJ2LoqV4YmKKRDdyqBkFRLi5kGofiI2GOsZUohQbpp61fZwvCa8EjROT0PHTWLIpSNK54ObLw7m4abrcc8slob3q+FhBYB28IwaiTe3QislPXcGvHIRuyZiKF6dJL0XF
#WC0IZZgrOsWUl92hDhdS/fAPPvz88ocfPH/4eK+QahRzqXo8BD+0uJmIjZY4YhlmhAYIim0cW4pDR8SkqU+wJ41OCzhP8NhOikZDbWwGS0KU9A6A9dtnYN0/HX4Pay/BOmqG9fDZj3/n7/78h08udys/A0GmtpmonGJHJXYSAyiuPLaNHNjyFxmZfAnAwuZKkjipWkZvsZuummpKwOLdS8ECOA3NVZwGSoF3kROYN7DpamSWuDgDS9LJUTMBsNaBYY+NVxMV7XAVY8uoiWCdDB7bHkKBVRDvnMMquCBZCCcOrIvHn8Cjmt7/0ecPH+9mWNMUyOCInTzlPZs4m7C+UsQT2/Tr
#hcBOEC9weu2DITHAvGmsfZ/KrkbOAjERgG2xv2JDamFljw4sVmTd3X1Y2+75PqzjZFgLsDK1binDAl4dzrAePP+b33v/o8uHu4VU64ZTagNRI+8aiYemnhrc02ZiwuEOOOVdbInhPNZNj4VpB6JCMvUAGCagO9ZS0BDZ6HHbyaEzKyk6TmcaNj1RhriJAbCCqbklZmo7vwSGcSNr3tKgoDWNEFVKu7qBjjoZWphEm74LnAytkTQGcuLAunj4/C9+60/n0o8ZWFXXkTYa4oBW/UBG0kyY9XiI2ErcdyK6BCyJB4Zteu2+7qwPsuuJF5XoYQLz2ERTd46yfjW6Vcvx8RdiKHZ0
#R8BCmDUbMXIm1hGAlWG1w6yjACvd1vDg2U8+uny8V0h15FyE4IVVvHdRcCmCVP3gg9TR8F4H74PlSmtHYTDanqvgwTbywTsuU38YjUj+MNgbLSc1at7bNNH1HKzzYNqVvRMuKBkN2NNMYaPig/NBQyv1JFK8kYuwNoQUQYYg+OgNjInTfg9rLufy4ScXj3eAFezAuYreCS/4GMLQSxmE5CLOr35ZqLQsaemX1y659cH03AQ/DvMEL5wHs3N8lMZQmQIeWf9R7OiOgIVoU602qhg7E+sIwMqoyp2jAOuz+RasS/hrAj159JlfFJe6W9GHaUp7MfoILXTDpmYWbENIKUIyr01+
#9pmngn/I/iG6GFOsWWBwfh5c5qR+CG4TGPaS69KCPcYl8sYwR4iLKcSTuB/8DcD6eC6k+gk0uVQ9aNqscJzi/grnqmTLwNYlbEYWEzQ+mdOCh6hJcji2/rDIuiNgoarZ9UNN/foKpii3e9Y3KA8jlLeHhN5geBcuXA8Da//e0eNlWP/+FD7EAlwtevqL/Be423G5m7ez1bb2FXe3Hc22VwNkuV3H3M1t9tqLcEKPcXktsPyvPgNgbVf46ZMv1sBy+0uWX+P1hcjNdiRPWO94F0wLm2Prr4oj6BCwCEVlFuxmLCHAGUFbz5Kguc1zEzsQrl7Hj9lOy3mzcUNk4/7aWWhFrllK
#uhsUVfj1RDsJnv0mRSi2nDpmhvXiK/im28Ui6D356oW/iU7kqyF3qMOFVL/4l6dPtit88enX/i0p+KPrn4oDukNgIea1kRg1CpWL31IPFVoD7dbHtki2GXF7QoKhYmXrNFAi0aGZcKpBc7SSLZOu06amiJjFmG12hTZ9glEn948I0Widy+rXGbI5fmoP6vgZVmoOcOsHB2h1owzrmy9/9vH6XuxHH//sy2/8WYd1A2CBvoAca9Gjf/35f9+nFf7d4lWdDLA6VVR9rOacCn6LcgbW0ib+zD4a0bgSDUrIAFtyTi1aj+sdlM3AWti3+GJTrh1R6hSbI3UCeltjmam0icOTyzIP
#raOtMVguKOTj2p7jb7qHdbT3sDKrdjdvG1j+xa+/3urX9/b5clnHB9aLX+UV9vdphf+k2NeJAUuiAkmOR8CSqWttZFGbwagSa1RJI1Zo9kEWD1I6iojWGqNxVKZGTBu+SaZKuWql8C0SbWkITBpprQY3FOpKV0SbHlXKCIVaoWlnbFOHacACjNow1I/SpTkrCePCNYAoNsW2MaPnaCWMrGAQS9s1V6HB2ghEpJR2GlL6J4VtR9cnP7Wq1GAF6mBPwZysu7okzFeEGVZLIR34eYvAAn2z0X36z/+Ajgise7vCf1vs6QSBVaK+p6oMNcyoCt2WE0VyqAxSHLYw3LpGaSQV6hUC
#mnQGmRGJsXS4cgSVc4ZV2hV3BfNIcNXNFGP1RFYeY1OuLC0dGUfUToi7VVEX1Kf0iRikekR9IRTiGphUWRhHjV1nWG2scCjEgEaBynQqVWJjVZWW4oksGRZqQtG8xHUoxxH84NwLT7oRVS4D644zrAysDa/S73fNsM7PdL91nZ/pDrLFvk4SWIIThQbboXqUsa00QkzWunRa2T4BKw58hWSLqCYa2LSULZU0Ku3oAqyyNCsORHHl8BKmQGDJMMTRDMA3OzJVo9IgcEKNVKFoBSIaZhVIkxFCmwQsGO9RbUvoj8sloSXGKDuCgVpRIdkgLERkRCMIlYAFcTDMNVgnv8qkIydg
#2ZMA1itvXm3qUvzxTTOsjCrQGVjen4H1VkSKfZ0csARCOFRMIlS6VnVIdaUrUT8CtizZQm2p28x07VYIW6QoTCQWLeOqQWgBVu2KURiK9oGFXSIQmElIQKKuqBdgzYcoXbUPLDwDS6yBVWu2Jg/qDVIMWYYMIwqtM6w5TlGaSjcwC+sCfFqJan8Sl4RLhrX85AwLoAW4OgPr5PX9AxYvruvUgDUN0jWokaXoNR10H9tyEqOrsUGdGwRGJeoUKud6y8yiwfSmRZomo1LDmGJoM461WfUALF+IlkwEJWxABGQa5EUp9CCKNgzSI3DCdhCxJLEjBrVu0MMSen1J2K/51gXaSqBZ
#zfwgUh7HRzGiwROp+mnOsGjs1sAyALYK/CSpTeLnKowynlyGlS8IzxnWO6LvHbBUcV2nBqyqaZsVQhUuWAdwahiuS0y6Cq0IzOlo8qkxWm6wqsBGO9gjq/mmgqadR0jbtuAObiUtcI0IQWCsSoKgRbhdIQaOCDNsyrpGYMGkRJTBHOhTMMyHKwqYAeMldEENqZYj4ZbB7ryBE8RlS3G1SodgDJoKp7kbv5KkIy9HKGadyqeE164IzxnWu6DvHbCq4lWdFLAKBJq3xdzJTbHtFEubbettHgfNAZYwi//WC603jFVSoMW4tuVwy+82SD6zvaPM7fpwu+eV/XIX2lkn8inh3rtY
#oEMZVmbVGVjfrjOwbl9/VhzQEYFVsz1gUYyKowpRpfri1L9scwP9xhnW9ftH800Ni/XtAOub/93qXn3qfkBHBFbY6t0oAXRYf18cV2/+8nNDiyzSFMfWPSwudhhYu+nV60pSwAbSrlsG1ouvv/pyra/+50ystwEsozbS70QJoINyxZH1ZmCVtMli5X2Dx9F1owwrkyp3QWmb2tvPsH756cU/r3Xx6S/9WbcNLCek2kqo+0CsPyqOrEMP8CtXG5X3Ltk5vr7LdwlnSmVa3XqG9eI/Hz3d0aP/evHmeloubw4rP3Ph+tMJblE3DeoODN02sILQMSsIE9Yz3t13uv66OKBjA6s4
#F36+swzrW6gFPzfLsDKuDmdYv8iFVB/D0wR+7hdF+A1x/aSpkN1jXNo3FmSOYdOZpmUD/tPcz4/aynp9sGw+OHY9aIjfemaLPYbXnPftAytYEcNWPhq5HCQ/Dysr5HbRadbE1sXRdX6m+45OA1j5U8JvKaGTfyDDul1g/dujbeHnyyc7Txy1PmgxMRGdizy1zoPCIAO0cpzYuNjS7zK4bQIn2rvkLbohbYdORsV5P4eIoutkWHvDJmga+iHmGNuN840Na8vGfztumt0ZwfbdANu1xdkoWHQ+eyxtENaMYXnSaQ64GYfRAL08K7ffAVhGxrAjK8LmhLvRR0NtPl5jfWpNcNt1
#iJ0K+XRit/2XgKGxnzZu2yafcl6t21ZdXNMZWPdOh4G1EGuHXNvtPrLgvqxbA1YupAp6+Own/5jrEmIV4thMwoQw/T971w8iy23GDQMLi9lqCg+EaVSJFGkEaVQJEhSISBGFpIhcGWNVRkWKGHUhxn4hRti1i4cLo9QuhgRcpJnCkEL1EFLIhRonRPXA5ftmdt+c7957e4ePO7+X992t5ht9//Rp2R/aRaNvFqZM6/ood12Gy4GiBPpyLjVvh4FOBZoykKnwDF1JaibKxLj2VVKjE3pgREuN/krKBS1HV6RaO6qINZ2O1QQZGfLie+1CfRSkGuQcST5FBRoJV3JEEwg9zVbP
#0eeyaKDjctQrNPo+p8oxIRSiwyd+Mg3IYUp4jzyYLvx3ASz3NMAqoVWakpRcyvU4hZmMGBSSXge+pML8vCaRsYPZsrJgVLWsGWSrEJu85L+I1+SgvXsSu6v0CrBeOjoPWNtWrKetsFYG6NYrrJtUfv4A8Or9z3/+xntb5Wcy1Nnz6ocySMttjVItyw/WulJMK1AyKhmj074YaXMGjVQ8qE2iNbqVEdTrxUCqERdzKcJfVMQaRSt+tMDWl8F5XDK4KlVNGljXspBTjgqsixeOjtmIZU03KBlKdE6EpfphZwJ10mNUDV6L7+e5TNkJmyG0J70dfXFB6eUAeecLjh/0+OBpLbM0
#a7zkvIgRjPIA8sIjBPdeyyEPWoD3II2LaJvynQMWqbUykd2UNGRrhZkm6iW2sXi4A9KtGLnVkMSkRSgLYFWciWX+BiNmC97QQSjYDPhm4ISVIHSG5CSI75rc7hq9AqyXjm4AWNsia1tZPb3212s3+MH9VoD1+Sd/fv/zX77+1qePthWWsk7wmVrg9N4lahXLIKCSlYlJNlOHRW68aVXkzBKVeqOS7Y0gSbXWdgpLF0fDbBWcs1h5zxwiD/H4eR6JNL0bDsJ0diJVqkKE6W3sRMypWGP6CX0dsuDGIoTBKLoY9kp1MPrEexdbqdshUidFwXGRkIvhnlrX6sBI8HSmxPaqUm47
#AaPTMS/Q1lnriF3jlU7ojpnumF9CRJUQt89O2z7GTqu9H6mV/G4Ba6tLOPYTk8aPylFVe26JLGT0zHEFWdlOJbYkIaQlODPMpl6a3kOrglF+rQ8pjctEKO9aGZV0JAYKDlIrTHv3ZSl21+kVYL10dAPA2h7PeRpmbTtIbwdYNyrz9dP3Pnn8m9ff+uxyIVUqBOEz80bMM3OmMwqLbWUSWHTC0flYb1Dxi0hKHUjsTanEz5W6gcyZZkQnx+nyOKckeQi2Q8joQ55SAdvZsqGfZscSqdJ4WmdPKgs1TXnyph2Ym6d+kmysiCJynrXAVQlxJVXH59inC+ZUb2SXJjDRnSqEG8oq
#SbNWF47N1F5YFkkBy9SZsgKFbzkXrXMQz9Hcj6gltV3yKwhYQmEO1dvOSWBJ0BhjzHcOWFPKno4kM54KaDGOdQkHksjIqeE9zh9NaxJjqwxkkMr6fmixzL3p2VjAFedpNqyWauk8dhI0JTGCjP14IfRdFyr84e46vQKsl45uBFjndmOtza0A60Z1CT/90RuP3wS8ev9bhVTr7BGwlKqVO02d8QgMJFrOg6OLZJ6qktXTmkeSRkFGGktlNpKcSMqgXefSJ2EvABhqueD4kaN6zmUGs+LZQHI9ApbjtQSSqS8QhUnXRxpqhlFYokuqQtdqRGA5UwdOLJ8jTZVbydZxTWXOnafK
#2ohDh6E5VpmrlgcGlnyG0a0rLBh6mYVd4tGJjgW0pDGQn0M/EMrUQr3krnfCAhvUGuPOASvnWYhEUjG9c8RxXmHkA0l0ZMKaAEojdDBfLRs6a9yymPJa1WqFUnWqpqUpYwhwoAV0WF5jZ4xNHB0MdKxC3TFg/Xp3hh5oW8OrfQ0PAlintdWzTnfH1+0A69///eYGXwl//MYbbwJeffStUvUIC9SFLviDD/0weISg3peOVkNBEjvvBy1q6vUoxORT7xUdbJ8CKVPv0pQHGw3JjgyKZRtdH3PKodXR+di5gZrxYAZiJlKFTp0dmKpUoVkXw2GQdNRtCqOhJRXXhUh8oDkTh7dk
#jCRVZpEJORUvg+sGIVIYcm+LppPDIVbLptYOPY6OWMRCMJ1S4WaNV8hYqZuFin3E/NavhIPpE3Fj62wf7SF4yD3kOwesLgTRp4GMPkmheGasdnLkvPSjpilEVINUEHUp5JT8mKfCcNYjsevcK7Os/HxSfOhciJaXiZjkJ3AQ40hWwHrxdzScA6zmQOiJyOEVYt37Cut6VdUTXCF/BrCu/IT1zdfnAevR45+99Rjw6hJgiSEXr6ryVRMFraHUIGDJWI2rbpFYSoMzJUdG5TQyqvMkKQslypwNCXkaOOUxZ035UEDiy/JJZZTa6kC9RCKpyqMsxlbPqJqKRzwCYyXiJKiWSRPw
#AFYWjYLKWQbwkrgYZCrKVU2Zy1MeBaVgKSBeMSQmqqKsKlQvqydCignCrfgRZE5FuyVeTugkVGMxF3MELM5pKI4I4aoimmIMau8asPJAKYXog5wU4ePImNRFKirSJIeMk4VZGzLoJYnAQBk6lK8OR1qgDU7PUkHy4GAonlIfdMkDo2LMChwkOVZty3SX9IPdGXoIwGo6QTYS/SvEuh/A2pBq5a/8rV1ANwWslf/HO2cAC/dhPfrs0w8+2gDrtHE04z+arC32Iwvd5SjJGVFskZ0alCKzCvCyOUDKFbjVa6Sr0RJpYTPqL8K1XW1PXej4dAtWp9GdnB7jlUUrl3WgKdWZqXqK
#vvjYDBfV7RYBS9i5HLMe8zx2Q0b+jvdhrRlVYNcUMcY2pi3r49SsswO0KaFRTnC/8unam5GPM3SX9JPdGXoIwGr2om02OogHWmO9VOc13BCwnrLb/Ql3Aq4bAda2vnrnF2d3ugN98AgaRKy/TLenbYfi6bpxaRNf1Uk50lW0OdmEz38KaLO6an3NiFPCEsqfPuirvVWYklY2B8J6Xb7rTndfpks73UefL2d4Nfv0jLGlM09KXZlebO6efr97KHouYPVXzsMip1On7hdEmsNzojXNOeszvfeZyi1WWPD3rBXWerkhYMELGcSrXz3/WcIv//Tx5WcJ/3afZajScA9BxhBzvo1+
#2vghDOU7P/zshnKJfHxxn37e7x6Obn/iKMGT0MWBDHjbemj350JcYp+tvW+kfhp42ChD4zD4NuSlgCp6OhyuR2oCb/anjnZ38NdGs+WJGvutf70+PGBdqp7zLMwCeu3sD+54OeHV22dOa/ji4w//eKQPP/5iulfK9xGj5Nvp3972uYCVRxfiE3L+xcUrtnsufd8ASwUse0N2BHgsAgHtKtgO98SOI7s7Xk7Ndge09a6e7bf011c/Noe+CQzYow3Svl+jaQXN5dNPj7XvT7GpwyFustWKm82gC3C9OrQji8xDAda2wrr+2/vyfxawkJYr4tVv3373DGBNX/39yxN9Nb2iM3Rr
#wJpyiv5EYXhx8crsztH3C7Ckw4IR/V40jXIyNjvpBfQc1KHpZcOc7RvG4HbHBLBNJ4VnTau9bFpge+rBkDp7QG/Cm0MjmNO7prPGGYDCVnBUFUo13Nmu8VX3HAGLgi7GAbmCdt8wr+mUOOHNXjWUW7I3niLI8K4VEBSU21h0FxmGJM62KATrbshqr7ze7YUwrkJ/c5DCE/pET3Crd63cNYI0D7bC2rY2XP9CCK8bA9Z/vv4drK/e/cM5wPrnv57Qy1SW+B7p/+LE0b/uztD3DrCSVHLq+rExkWJVG9sHRKyRN1axxNS0M1gNp7GTaMHLLLG8qexHfpiVrJbnvo9EeQQfSZxr
#hkCTakbNMgJWVzVN8lBtL0am0kHm/7F3/iyS224cLx4QuDC/wo0b8QNVSu0m4BBwExMQ1/iOQM7FFbnDS8IijqQ5F4G8AdV5ByJlGpEXEPWqXSqFtrgcN3WKPJZnz7s3O+vd7N7NbOKvF62s549cfZA8lsQLDYpjTDPGZJuWW5E6QHNNlcpEB5kDEapMCmYopuh5jp36HAhpLU9DWwaWY5cKw0vLqrTTLMfYBnzPa1emY1ZRbWThea55rcAqbuvMAOj6AMDaQdaVzPrkplPCLa9+Wvd0/9D6T+zp/n+yoKMDlm/axudUE5NDbojrGyshgVqCSVUB0JfxbFPoGhizGABdArJH
#pJaAZSC5cI30KRCgtdKgOcZyBdBEYJkECpW6BNvHXNQA2hRrpxjIbApcp4YYDgTaBkSLbdBIoKFrfD0ByxBQBWCmPgb0VT1geEKAuSqBqgPCatODo5BrICS+E8OEsqx90/lUF1D1mcYk1eGAtfPafSxuOsJ6PQkrf/wQeXW6AmsF1j3oS7KkowPWNCWkOrEZ5DpxFecZtmeqkhEysowHpEJXR2ApAF00PVUCKUM0BckbyThFW2FYo0EzqLuifwcsbEdYbIFVUTsBq9vGZCbBhtQkmo7AEjCNsJoGuOOcpRFYVE+v3qHsAVNhGtFTDB/jO4PdQa1p14PJgU7AMun4HF0p1Oin
#OFQyM3A4YM1v3ff9UHjNCGvm1eu3Zz98gbw6/WkdYQ0rsO6uH8mijg1Y00t3Sg30PZUDSJmXFNDQbjjUllUuKQfWbUCKsZUbAFP0bT40mSVgKMiCOcYLwFQ6kyYCqyeh4nFKmG0Es2VmExCYyybMAdegObeMc4xJNw01deqgMaxKhE65580mws6IvNwCy2yBxR0bCdfXdNslxc7TwmWdzLQCm0M+FMk8wqrowFgxVmsFQ83/OvQIa3c+OF8LwBqLszc/P4q8Qv2yAmsF1l31P7KoYwMWr0fUZJmAtOtLAUmr2gzQUDg0VL2kQERfN1CNAZALAEGzvhVFIggRGVQMStWPxqTt
#6xpEPubkqq1KQH8tVAWZwNB6zEUboAJqClWMgcwIVUMqEqhVm6RS4H/srCgBctkLMsbRTGDJAG+aLsV6VWy7BNr3BSRdm3ayrkiTAvaSQcwn8vGRi9FB0OmRGsEOPcLaYdYysCKxJmydjbw6OX21TglRK7DurE/Jso4MWJcPPb14OKoUcxMqOl52hcuBc+tYbiNzM5+UOtUm6/ldZgicJ5kjCWwD5h6n+qX8c07U3sNV3ws55Ahr/6FfC8B6i7DC9c5vJl6dvsLrdAXWCqw76htyYN32S/f9gqTvyT0IcnW9PVMJebj6pyOs3c0bln4lRF69ffNr5FXUqxVYhwfWA/+owZLD
#aRlYJKlymJUtrSXMyP1oiUcPmVc3B9ZMqz3jqyVgIa/Ofv3q8VME1kvk1cuTlyuwZh0EWN7Zc7kHySxGFnRYYCGj+KwyB3KtgNxZy3ke+lro2y5+3rM4ZwlYryOvfv/qEfLq5ARphdfO0pxhBdZHBZZX8oIe4NHPghxcC/thJZSdi64HPy/rgyzNucyrmwIL2yKvnp8grJ6jXrx4H1h+Bda9y9thH7C8koN/J9PZy5Fup47lgha8bh7mbpJRkaPQuuPoro4DWJdO+rqKWTOwdueDf579MfHq+Yirb5+/ePr0t7DOCT+0nA37gOWkv6Cgez9E+RC8G/xmmBXm8tzHj8VUH2bd
#7tDX/WFzV7Gbq5WRPfqIaFj3dF/QYYEV4bT/e6zrgBU3aEBgoV6MtHr29BkCa4dYq+5XLoRrNvAbrtjAz2mlbPC2ueDbulja6DH5aB9Ui2Hvb8XjO72fWH6PCR+kVRdsrnVzjG6ujvqcXCkgUNN9yFqB9dB1c2DtP/FreYSFU8Kz75FX7/Ts8ddf435Yqz6CbrlFsk45pyKY0g1+u9WqZwbLgRk/BL/1oWWQ1UbKvzoe5hFS8IGPad00BPNTIzpMlV5uXLxFE5ZjJeZv7KaWAYO2/LLUxow+BlXexfTnZh/zfTd/JQQQayj8V2fQsfM2Aiuw/l1aANa+V+7vEWt5SogLciKw
#JljF68kKrFlHA6ygWAgmbwNCQivrTY+Y4kaZ4LgODu+iz2bINXKkLIeOR34oHcZS+UJutAm2t8FZEw8EUgo7c96Zoazs4NHHo0lhMucHg46ads7F/tz4YFZpbmNXGu8NWsab0ewjwQzGWZszQiBhlGQpywkheZJmLAXqyoSgKEsAW7BcgfVv0m2nhLGIuvql++5UcPpm9OfPkFd4IajGvyePnzxagXVBxwQs5zYdd2xoCi5dUTIZWFnmXWDGFmU8zUxRJwsvS53nreTBecMKVgXDC24KJan9m70zCJXkRu+44QORIhQYaoOLTSqwuqxIlhwsCCF1MAVJaiHFEFzrJIzLsDls
#tmYPXnkIbDbysMvA4zHgjcCX8WEOxgcj9pYwIHIOrrvOOmoO5cPGTAX21DD7SfW6yz097817O7a739D/qpZU0iepmuH95iu1StKsZEYXrPHWN5xVE+8nwdC8dZwx5lReFWVFmUNDapqU6qqbKsb6Ma7/zAprsGPNu0lyySZJOfct51W4QcFK7vpf9FZAYZRKpBYDBy6pE3rI2skUkoPUSpPC9UYfPayXSpcH1sUD7/HylV1eIa3CgPt/30AHKwpxdePmjbduHIG1pUMClnNxI1VHu5Vz1lZ8yvuVwOuhLoeWeud1SrNqEnzVtE96hgQrm5UvVFVPzpU10xNrbFWZbBhdaEHm
#tkRg0VXTPGn4NPFW596maoq7bfNmYmbFhSx83O+MdSuV+7KydSnYquo0G6mYvMqlKcTobNEPtPsHC6lLVAMJmAYaAaIsfAqiA5ODppUCkG02ZmAYHIH1EunqwEKdNxVrBtbuOu6//eyfkFdIrOBaIari8daNI7AWHRKwrF213FKnGTPB0Sknav1AB2Y4K3kz23jaSb6qm1XPvHVMu6nqSu3dWEI3Wco57zXzoZ+Gl/mAwJIBWKuyG8euRggNbBi51KwqmpGqKe7EarGCpcZbNjDGeeuoZlbygXo7irzkpfJeY8xFKYCYQudx3QPIdK4JUwCVBFNgTldjWmAmqHKvwDrOajgM
#D2t7Jb/lkfBZ89vDCu5/dwNxdSPg6sZNjGZk/Xo8aq1DApYfZa4QUG5VV3X1pI4eVsc8tVX9ZLSzzcTaAKwagTX5ideTK3RVT9bxjoqJiifeqwAsrwo/ZBZdsAaBVT9p2DjxLgCLmokp3j3h9Uj1igtReD9gBdqtROaxYLRTQ+tJMF+IyWI7K4fFtjAr90e1ADJkqoE0AAs63QLzKWDGED0sDSDr3OwbWPDqa2u9ekTWfj2sbSfrfA/r///vi39DXs0O1g1E1k0M3kJeHR8Jv6SDAZbXGWOIHMNsxZiURcnKiXJOlWdmoHGYKdhQ7kU5iayVKaMdFtBmNIxxU0qTK1UwpmcP
#y3JW5oPKOWOTzBpfMlaOMnhYZuSqL0raTFVuqn6qaGh8lAUvqdXYgphUoibJJ1mw0jcYWGfHvmD/nFQCiMlzo9GiAKCrApiXRibQu1xykEYLoIqA3COw4A+//5N7H876z5/+/atHYu1rWsOyserzHglxCCusKBN1Ez0sPPHA8+ZxDOvLOhhgOWe09qNzgxv04L3RIWW19Rh6p41f23g7YCMmpE0oGF0sHuw4mNFqE8pRmGmt9YN20dz7s6ounDY0MMwmbsS+UGi6dIVGaIvNDaHY+jjpoU8hkCElkBQZYAqYBuAyKQiqSNIESJ6TYARpQsjegPXm/ZNfrXVy/x1y1H48rO8t
#ieePYT1++PYPFt1cjptHYH0DuvLE0ZAXozmBn3jEnHi52JwVr+3m4pi28XrdYMyL4cZyLl3ytxpfrrb69ev2AMiy4lOIyoEDcI0XqLkwps+M9gQs+JOfI68WYv3yO8s2WzEii2AJF5vFZFdX2wMVtlt+ygrOqXZx11etBHsD1saxWlLLGNbTk7BwACvMZ8AzzG6/+fYPfojHzZvhPI5hfaPafTXHjn6jSanr8vbzn5GnBHVcaZMD2YMuANaf3z9d0wo3MD/9+C8hZqeMsxSAtbCxzGpYh2RtQ+P3Ssh5As4vKCUJ0OqsHBJONy0XofPFDGgHVXGWMUddvrk8R8Aa2M4ouufS
#sy5gb4Pu29janAisx1Gb4fbHjx/dQVL96O1/xc+cwAOFwQ+PHtaiPQDLazHYjbS4Lov7/SPZEcAc7EEXAesvPt0A6wEC69MzYNWTUK4G1mx8QSh0DDebqkI1Cd9CVW4yzqL5XPZAjZpt4mcJsA2JiSgpTT0noR9ESC+rmtIWJD/LaFOYgTXfVGh/6X3zqcpw75tuokHRQkxGxYKdQPO9AGsZuXrWGFbQDKuz4POHb/8o6haes26/G4/bt4/AWrQHYDlvxCJ5XXilyYHpAmB9cvqrD9C3Cqx64+OTT9bAEgDFyCCDhPOE0DKHQmUh1FiAcbCRwBykKclDARrSPMP8gkCRQpEB
#K1MEVl4mERqcp5CWDCArGYE8w0taJqU4K88NVJI0CSY7jeZJ7BiyvCgzSLIArIRhHear0ElGsoxytB1oQtCQhJvKQ7NJjp2kWuZJFjILIEXGo+OUZFjOaEhCVtJYBQhFkyQvsA5nIDmW7wFYa+0iKwJrWcA9eFu/+ew9RNXMqbDKaDzCeRePZwDL2aO+Sjl/LrC230W+Puv3/TE5MF0IrA/uPzhFXv31t3724cnGw5KQQN8yBVLInMpuyDPfC1fkBrjqNMXiWqddB31DvBA+J1r1EwcChsJYgyka2StobKdVaFAIyYjsVANdr3oQg8x7LSvuO6MiQuSgs0wjsBKLBCGBOdIQ
#5nvpUmYCsJQSQ9ZMMiDF5JXvBpFo3yW9EAIq25sBmxVF35m68LYsFbSmtxVo3Y8cEqAGhOl8jclc9yJ+j7yQyLzU6SYfhMyl6cYKvnFgfW873lkiGWn1+DfhbZzIrkd33rv17q24xmjkFOpuOGK0Ayw/HPXVyg5ufLnWdP8bcmi6CFgn93/6k49PPn3jW7988MHpFrDalkriKRBIc1MnPoNGZAaGNlcCi6uV8sgfBFYBsqokgC4hwYzCdbnKPaee1QrAcCCJKwFaU1Q+IVnlQPbAByBQYjDkIaFqUzKJqcxmhGDnAkA01BLkZqFB0UoBwg5MFu7QZLWGzBEugTvKPDU0tCV7
#LMxaA10DlUhtCtSCqaCRAVgaZAelwSR3KcDQ5KqHNFMdGQuQDRDQWE19w8Da3Y1i4dUyhoVBjL549DDwarOGO56RVagY7wBrsNfm//lro8G/VMD6d3JwuhBYD975g3f+640AVECrv9fej37WAiwCqmIKqFFJqTtbZXFaRq4TK0TPIYlQc0XbID2gr9sGQFSYzURT9W1DfSf6LOTKkFsok/amF00mhbDBsu0D9OLbAEDIUECqhgBHYjEkoRbUHZUhjMBqW4BSgsnPgNVDNqRcQm070VJNAK1EiR31ykAfgEU1kHRIFZ35S2M516H1ynbE9qJnTHdDm5j4MgIBxaHUe/Gw8NwK
#lkF39KkiruJ6fZ99FGl1G49ZC6xitAMsdw1X6T10+Zds15wD3EDhwkfC00/efO31b7+PPxduASvtLHAFKehalWDqZKKg2syAKSFNAW0U5GOOwBoyEHVpIBtLwL70AN1UZC6DDFoDuSuAJCnIplRYzA2wEe2BuSxJKgkwAwupJldZ6Lt1OeRpbQj2RMcMw8KApNwmoBqwxQIsm3INbCCQEVtCZwPl2oAw6DuoJHEM6nnTaRWAZSKwDBBISeKoLiEFVYPqkiEFge0likO1B2Dt/k64HAFY8akQcfXRe+/duoXEWjRjahMdt/n6+vXSbfPFyeHpQmAhpt787s/Rv0JgrQfdy1Eb
#kQHviTIyLa0wZWKEkaSQQAejC0iCjW2grYlKoWtA2t4EYEEvobIJfoyAWsuhBgKJNLIAMZgKGxQa+hKgGUzJewBVoAE12tSlbyAQy+qhhN6YDrgVQw9MgmDQGdMT6BxFG5VVHaQ6S4wkrY2Gem62MFpKYL7mAkqjVQ6SQiUCsBT0HJiae+vi98i5lbpJVAKpMioTDEoJe5zWsDvXPQILzy8QV7dQ6F9t6+584oHhEVhHYF1RHTlAPWdaw+mDTz/EaONhoeJUfIwgyQis5+KnsRBIlkC0WcdzUwCaAdko1sQ6s028gDTFMN0YpEv12Cgkczo2HI25hBRmk5ABIUw2XSaxNQjf
#KA6DQULiVQiT5RbWSpYkNrXuMo0lsWGITe/vV8IFWjuD7o8++jH+MDgPtS/DVxvNY+5HYDl3BNbV9D/kEHU+sL57chLmjJ5+gCEC68PX4awANokQbM9y37aJgly2ets5AViH2xewGGyZf9l4vkgChOCpBrcqLRO+ROfYcpfLHW9rtynYuZ3DmNawvPyM+vzhnTjl6t1tLb5VTIfPr4/AOgLrKirIIep8YL36s9N7p2vdO3n/20B+T/G6JF+1IKNwOcO8rvNDeXH7hT2sxcmKHtbnj+5s3KtlLsMuto5jWKh9A8ujrtHezzU5SF3w8vPrJ/c+Xuve6RtAfl99PctpXbbNQ1rN
#60WAtTuGhXs7/xjdqzB2dfspTG3rOIa1pf0Ayw9SrCWVO3T9ghymLtpI9U//9s21vv+dg/mjv856cQ/ryxNHP38YeIW4QmQt+o+tSQ14xujoYS3aC7C86c2wkRTuwHWoqw9fuIDfcSPVwwHWM17NuTPv7IzIerbuLvFlgHWtXhk5UF3gYYlh9BuNUvml0lP7o/olPEdX+ofyl7deOv4rciktw9lfvY5rur+oDsPDWgbdI6/exQMHsHZYtaSu8Eg4HL2uF5O1l1oPyy3rYY1IL++sdot0rGdCuLZZwlmD8W5HI2oXTti0Gc4j1pK/3f2/kEsICMnnRJZdAllHYF0/vegY1hLg
#8QryapnNcJGPdVkPayyK0R31QsC64hLJhjHG1aSLwdm1KTUe0zGcbagcMWZitC5a2bErJ+sWxbTvGG282oaTxdq+bhbrrVqD2s2z2PH/kksooZDZDDABfQc0gyOwXjq9ALB20fVK4NXt+Dx46zxaXQlYvs7z2u/+Dcbomv9Gv62DAdaoCq3bTHnrPJa7EUNHsREfuBGvnNdQjnbsoR/nHO+nvpxCGivhZzYb+0Ir6ZmKVjE3llsEVovW6yVIZ3sbyyULnc7nYm9GSlCAisGSDOlNBtUQ5zsSjBLQFEKd40aqL5VeAFi7+xMGYCGqnqu7lx10zxNjkvzph4pxmqOj7/W1AIt6
#v2q4q5ziVLiKceNZw5jxyI2G4pX1ilI1Ok67SXFWDqNinFeT5rSdupqLupm3i+joOE1NUkjFaDOJqi76cShZRX1TVrQf+DCKZrS+qTnTo8b2LE2qpl919dS3Y82YiO0x28jkd+ydT4jlyH3HB35QrFgEIcpBJK5DKmEQMckhdbMgpEyCDhYkrA6bQ4UcNocan8RcklCXvUyGhUyKLISBZY3XizG13ovxwhYYjDEshdnTyl4GTE0zB1101vmBXVVqtd7r5+7X7d6d7rfWV1KpVH9+egz0Z35Vr179AAFWpgamdQ1YNLaGUghbQiJMm0Kpdak2MuPYP7CqLKuNqUUCVbXGJfwq
#6QbAWrg1617Y9Wr6wfNBXQlYVSpEWvXabBGrt4xZ/9yxZi597l6cnDx3J27VTYG1BFLFjojOdMoxNuZVVxUDsZy6mg6dB1RTbgRjfMCiY2XvU8IG0nZY1bnucNWROowWWc57S1qnjcmNyEwbA6Q22VBjo3JTiE2Mk0MLx6jvbrFsieN0LPKxbGtqZW69Pd+ui/uwdCzHRYczW+abAvcpG/LSARcgOO4JzqlJE4N0CYY0DZgSWbIGUv2K6YbAmjd2P/WwHmzT6uHNgTXKJJFjl+G+m4vCSAT40PUWkQlYz3/5o199/L0PPvv0I7fqiwCW79LGUPWY944zXI7EDpZ0xFJMSdHH
#NthSxYSiY2+Klo6jYCajNG/rauOI2dRhSqv3DdlQqEFXZao423REFWawcUg4lqItLQmvpGIjCxW7xwirqioltb6lb9PUvpcL1IFSAQJRA1Qt1gAaMwFpl2kjO940gIAoSAwwkRngDWgCTZPrdUj4ldINgLUHrQiscCx6cDNgdSNj49jkudi4WUORpkUAVnIKrJMPf/L5R7/44B33/Z+9cKtuDqxx7MPgzI6uqBs61nTEeqOII7ZsvInYZqhJ6XGi8bBRhSTjpmYGW9cNVT10hR5r5oFl+43LA3hw22Ml2GiJJnrjO1XVZiTS0Tj5PoQ49lSH7r0sxoFRIQrm6zdjEeJB23+T
#EgAB1T7hAqDhWAGYAKzMZoZCCo2AGOwrMUkmRR2AZQhgJQ6MCNd1WEemGwBrJ3ROPO+FEWHAVDxiNt5/f2CpfrA1kgI13dnfGVQMTO9mYD3/7J1nzr34+f+/+OT7z92qGwMrqyrCBkM6T6uGE+HJhGmD+YCtxE3VhiEhdjYRG8pHShvCB+Lry5CvXFWNHdFjVY5hDqsu6EALXVRNong52tw2uKF5X2dNWbihSkwfPCy+ackQuncmrwcBxgAfBW5KOnqk/btNZdwKWMmGpR1vbFboAKyqhcylrKs48cW8SPs6NRmIMQPOQWoM7ZDcJrDgL771xqx/+vpKrLviYc3Iujejymsb
#VzG5PrC6gUPTp6keBolwf1rWgJLQDDOwPKo+OHHPP/2/X7z45Tu/cqtuCKze8rpWg+ta19ai73kjZd/Kuh1cawdVNzau2XK96nqpB8dr6fs2XMne59teqT40DI+uE7Vwvam1qdvWatl3vkbUqnVK8qZzoyjCTFewY9rY3ecbZ4Vzwjr/Mu7ZqFxCE1RlgCBhDYG8rnPICgCa5gR8HVCPMcjqOgNah+e8BCAEMt+4aW8xLiGCbzx5/PTdUz1++5srsW4fWMtmyXHSfcHUQqkLPa0DuzV0/UAKPFRZ6WyR13MUTZwNQ4b7/gxYH//oxP36yScvnPvup+u8+zWAJfeAFTWO4+Bv
#gxv8PSQ+N2V9p3HsQ9+Q9QXhGmPx0J/m431qcVbZ+/qhD0XRYFziMI6uM6SdmvWx/Ti9z+dn06Pz9v4SnYUUXZY1xHPKzCXTFdrNTwhbcovAgj/5j0dP3prlA6l+DdC2LgmkulNzsW44zLy2Zbhmv5vrS/awHvqp9gVX+x7Wg+t4WIMtcY+pc7gqiRtcVK+hkLIANSzA+vDEPfvomVuBdS1gua7tF7nByH7u0Z31jVfQUrT3gpjsVy6muqX7TltLm2G3dUyn86zgn9GWEnQdZZoB+vJ0eD+sx0sg1be8s/W3C5ZgZ3cXSAjEdKvzlEJK0IWCooAzk+CPL0iAIP9dpD+8Fhcy
#DOgm+pKBdX4OayHSPrL8cT0Pq8oLPZgiqzVK7dCdjginIJBQjTtDQvfJZ86tQ8JrAauXst+qEi9/R/1+cAf1HXQDwUvg1ZUCqT5+970lag512kgcN/Gc+YA1IJ+akE5t+gwQkD4lc9kimBHFujKfSCdMVwFN9poe9tpgO50/DQEmIdlrBpruFu1bY/KWgXXfH1f/lnAG1IMlM+UXaF3Zw+ryVA7dINOsZ9WyrCFPldYqzfvtSfeTZ//905N10n1PB/bDku2ZZGvu5s/Mc3TXdfme7lGP33/9W0+XQKoKZc2QRdL4CyURWFPqzUFoU/6mhgTa3+TxKYmJPxOI7X0ScrIGzoMZ
#LhHGmc0QRMws59RtN13uKLSHKZ2qJwOiiW9dOoUkarY7f4JYt7wymTZ4v0VgeQzdv39oNLjrYYXr4QKr5ZzvV/Swelsn1Vgltd1a0z60wMKUCIPWzeuwXnz44xfuc5/53ifrsoZrAavvzJnc3eTV36M7r0PA+p8nj97/11dee3crkGqEDRZQaZPn2kiUG25UgjVk0rQpIGBGZ0BCtYRc+bK2lYgb0wCWtokRIBK6ccINHBLgGgC1G4NzrTUB0erUmy7D67g2FIRQlgIX0oYyqI1OagZYgW/fSsiUkSpJWq2ytLWcDkNVCCDeFoZWKJNDY1QGCFpClOgaCETVpoBG65AYBk2r
#c2osoybU366HddjFmpN7e8PBfV7F4ngcmsPqR52JTI391tzIwLHqu65XmLuiOl04+nmcwDr59GO36urAirrrG4626O7rcmA9evr2o/feePW1Hzw+H0i1UEmf+x4Z0iwZC5A8M6BqkAFBleANiEphbEA3kKd9DbVO0q4QArLcERBy9rC82r6C3GTIMmAWTAuFSUmXAkry0wLagZJQuBQA92kKvALSBdO1C29kA3DhT6YhA9FA2ULHgBmwHFqO+xjvAnRRjFne596uIwiVOqEW5cjblhqww2lWDr4+g7vqYZ2LA31vGQ3ueli7x9zmhweXNTAox3NOwdDPt8XvOonp+tOcPR39
#nu7oCHRpINX3Xvvamz8IvHr0ZBdYbU0UcFtBLuSwFUhVK9sEYLW5yU1icqxTgxAkJgNZAjQ8txKVEiA3AVjN6eiNWI4MwiaGFVQU6l5pm0F4me5AFeCLWwrTL5WEZSAqICZYzTQyGDKTaKOsSLUiwGsohbcfbRXAJLSG+idQhEoAQwBBbWvgndIGMakdtBXUMWL1VH+LHtYVV7rHdPKwHu75Vv46fxzysKJ6Xei9zZTObsf2x3epVmD9Lv0VOgJdCqwnT//mz9/4o8CrLWC1ALjPqARIOqYqUFXSJdCITIMlZ1BruxpsjnUMN5+aDNoGAqOg1oUBoDo88AisHEHRpRZlXQ65
#TVQBtZzslMbXgGaQdyArCA18aeZIw6GwyJJQbQogDnQJ03R/BFabuMzbQhOwIPh0p8BCEUgAuqpbQN4K4AgspmGadL9VYB3Uroe161ztuFe71ArNrrC9zHhHhyrHo2MGVoOOQQfmsN7/xquve15tA2vksiuhlEnb6ILrZmDJ2IouxybGhsfBw1JQjBnYUFZbwTMT8CFajSrRtiA1tzQAiw0MEHAjAt1UWtvGVAFAqZGigcCxRjlQtrENyK4xHBDkbWMwGbivqB1XFqqeyw5RxyWhLVfeKKUS+GyrkrlsdA4INKEKUIBqIrgu065tWd5xOQRgJUq1ZTnV3+lvCb3mdVg73w5u
#H/se1oMrAGv1ov6ggaXRUejQsoanb74bbguwspKVKUCGEa0wJCXFeYJJlUFKEJCqCG1yDAgjRJIklhGf8x1ZmQBmJQJEWQ6Ac5+hwShlBCBnGRQVAURSgLRk0ZkiDBNQZVkASDY1TmiVQ6zw1ZQYAEyxCZYpyhhLAZVFiuHMVo6T2Via4ViEUKgMHygDHAzhUE9ZNtUfkYe1RayFTefYNT+vQShWYF2mP0NHoYuB9fUY8vmt/31rWtvwXgTWEjULUMwsCZoz4TY9nZUtpSGZ0vk6330pCrc5ajSoMpZsvRFokWkOlGZKQBJKZuvbtgCW0Km75mMKU7L9oe/2OqxlJst7WA+3
#cLU3GNy9rVFzVmBdpn9Ax6GLgfWn//UokGrilf9pzm0F+oIaQ0gJJGhbCVClagSFUk2CjkOHgHUt3dtbc7U4VXNmC1lr5OcVWBfrP9GR6JIfP/vVom/Pevz0dXRbgiXdFXjdrUCph3TYw7r6FNa8cPT8MdNqvmKyDgmdW4F1iY7lv/zLgPXKN7/95qxv/+OrR0OFO6wvxsNaFo4+PDfjHhTTXe8qnCuwVmBdrL9Gx6ILgRWR9eqsV1Zc3SUPKyBrd0i4RacFUiG7elizXjqw3NH8C/8LOhqllwALrRuO3nEPa8HVDKclXUpXDyvqpQNr6Gx3FDqSFQ1eSbLu6f7S9EV+SzjP
#YU37YS102km3cLUC6zaANbjuKETSo9EKrFPdDWAFXt2/uoe1O3k13fZJtXpYQS8NWMenOjlWrcC6fQ9rBtbhXRvu7cxdXYCreF89LOdWYF0klRytVmDduocVD39excNaeDUTas7OWibhV2CtwLpAf5wcrVZg3QkP674/r+xhzdA6oIPAOnHPPj/Vs3XrmD8gYP1dcrxagfVb9s7nRXMcveMNDxh8MAScEJNEgYjsRH3IJbqtGjYKoX0xzYLrVr4W6wlLopySoBnIKbM9TLd659KbZbO7A0tQZi7JBkbsHzA+zCGgbG7OnDQHz6F7aZ8LOo/s1+t+i/o9ne56e9+vXbL8SLJe
#Xz58pdKr92YA6/bFwFod1mKivh6wvvj8kx8/+v6jST/85PP97se/KcD6brrDOgms/Q+pviZg4XH5OayX4bDwlwYfPnqw0aNH3//8i2ts4+AvW/jmbhOxc8Dy6S5rG1iQUbaIZntivbo5rHhcrFvLKvfL6eNzgfWfjx4++LUePvz3jcUKwxD8/Lt1i2J+KxLmNMTYmRrG4Jf6J+oNQz/0b4h2Dlh/nO6ytoAFhaSrJNkT6/8dWG+hr9o6LgDWsmz0JcxhffRg0Qf3Hzx8/6NN2BnjkCb1uhXp0FpET2jXiPOYhM6F2pxJrKClG+bcYLWNmfWBqm/8nL+hv83w5gLr2+lOK0tW
#QSpzWJXJ1WOlO/NNydel9OUA63zdOjprEdbRlR1W/8PvbRzWex/+6MHD7/1kjnpCOeE+SBOiLwrYahRqDH7k7eCHGUG5GJBghRilnmIB5WcbhXcx8aEjbVcHDAXPKadmtmPxiX6oG08cVsNGrt5xr7VjwLLpbmsLWIRBugoohaUEtVZLzhFs/t4EcwZLAqcEt3XGlN+1gHUOtm4dnu6wjuZkPubzYof1YwTW/ek3KP/mT/7u8QosN/ZcDJ0fnHah06ZHYDkTRtEOvTEh1qGZC4NK5dj5EIz2XWccVu8QSdr44LUNoSFOF9ojo5hESPlhijpvTQi+76ibAzWxuz2dtWPAKtLd
#1haw6AlgMZjjaaVaAsmsNAduYZNPEkchXZ+QV5hWBUBJpoK5KDNXmA9LoZbYcungawsUg3Tr+bwFh7HltuWYh5ZRB9sNBQOgJQAp45uAaOKlyrFWSVwByYvv3SgG1wLW7auMCW/d2xDrVFphuh39+EJg/Sjy6h9+65uPX3BYph9c4ZnVjFeDFLQ6FkySMjosKVg1YB3Gy6EXQh5jjDOma8JNQwRRveDcWcppGXgqRcZtCJoMve8HQwUtx5JKKsay6mlnY8CzXO6B9eok0x3XJYAFWadFFTjM+3XKBnKSwCQsJ+l8nZO0p1A8LyHvC5LBUpK5fM4u57q76Mkknk0Jq29BTbnt
#O0yX/FK6tIfF8Cx5w/A6329ApIFmsNQGLeY0oQlsNa8MgBpTaBQkeMg2Bm0kWJ+RdG686bysRU/h2g7rxKKGM6l16869o+XbOdu4WvIIris4rPf+6vF7j9/57W/96/0XgGVD39GOuVKMAe8bMnJ53JFOaEWcKlzoPdXUa9GIY65bNoahYseOuGNFbeHGgdfHgRhHR89C8EPDBt/7gTXHfeFKPgZiawSW5xgg1vKx32ntFLBUuuu6DLBaBQlwD4I3Ki+6UOYShGjLvG0zkJnUrSJQaQlYV9VQ9gqExQIqKywAqSqbg1BtkVVJWudQZVzXU3+qzUHqCi2LblKQogXSqqyuK1XE
#rqXQnGBxjJKlyzwaPoxJ2TY55BWSgzO8JlmjKVS6TqFoG8khb3R8AdBl02akBBCRuVnTNApkjjXF9KFAVTWmWqQyvmGTYcNWCqxa+CyxPQPLocbKUknN45tB04LMQOgKJI1P5fHBqoJrO6wVWBcMCe8gsU4MCI9Ocgovl3VYH/7Bn/3HO7/7LdzKfwtYoyGBmT46Jik4GYUeArNC10Rw2QWs48pGqDYCq2pHj47pWPHBe+JbUvbUxVGkpcFR7HCYHFboWdePXFXNMHAVgdXFgGgN2/FZ9xPA6n13c/WLbAd1dWA5HsdPPlcda1yqLKEOjGOu40ZBRwlvA9QtsRJSEBa0dNDW
#0BVi5I2HyrF2ANnxyuddUTxnueUdkxkCoecyE5qoOimJbqEzjPayLKrAtI1d960YDPcysVw40Nil51qBUcwosI7pGqSBFHubf2SV06wkGOxqHhowJXMFlhrLlEX4gGOQgG1Zp6EjtWYCSlqb+NymA81JB6pjVk1VDMQXZ1TXdeLTtqaO8FHKQBJPoKPg8/jBy7qFzoIRAHlHvo7DmqGFx7nQQmDdPYiDwlkLo+JlORZ+XcphffiPv/fNP4y82gLW4Eg9MhPQMbX0WBfRYZkiCK3Y8ejnOq6gYy2OmY7+KVTV6Ap73NJ+GIgS1dgRa2noiEcaBVqGwfW8xmhX8rEruqrqieex
#mjP0jZp0v9nby9BkB3V1YHUTsLpcSQBXyBZYpBLUCrgFSyG1BHpVdy2kkHfEJoYZBi6XCjKfW4rB1HAAI2opTSWavC+TaHZck4G1tXFASmsiUNoK400NpEtQjoAuoa75UDcjURJKBcwUDpv6xAqgFjSDFJoKIm1MAUBLq5gFqJpibOpBRmAJSLpMCWIgiU1AaLBEdgygKJUHPb2W4sSCKoHbwgFIDUn8IFVFNTfZ0Nah5BoiGlVFHKQuN7a2hphCa2IzoE7ANSfdTzqseHfmHNadO3cOjv76pMNaj/n+sg7rg8fv/NFfIK+2gEUYbUJgtqEIcso4HSXlpD0WahB0nsOiZhT1
#MQKLTzFTV0NoCWfWMSY6RxmtR8P6wKkNPjiGARejzVgSQerjqu5pNwWGjvI3aA6r726yX/x2spO6MrBUCwkwD1pA4opyBpaAugFuwNIIldQLxnKIlbWCypgUbC5bRFVuCaapZYBtqG6pUnG05rAypKUnpqIsE442BrCmKuc5LOISlC1AYT8VFjMas2UDTJMIrBmBWmqsNgMrBd5JYUmjuAGoG+LptPgVDI/AYqouIQVmJxpZCsS0pONyei1w+QwsAdwQuwCLWUMTY8q8Z4wmUk3A4qapJmBVlBWJbkWlmohRuCawbm/9o/ACh/UdJNY0KlwN1kqpeK7owvMXFy5r+ODDn/40
#8moFVt9Z6we89N66ELyNud52Q9/5EJyb6/iY+i7GBueCx/uhs33oHSZhqj51ZmNFrGK7PkbDUDbeYZnHp87VYg87rd3ZIvlfkt3UlYFVhJbJIEA70liQXU4dGAl1C9yCI1VPeapUIQrAyvK5APK8ndCmIO+zBhkyJmVHsWESNOiQFJx4CpCLwvHSFryoTK7jo4D3XOZ1BcQvDiuCMe05FaAlVE0kjm2JUmA5gBjLqU9P2iEVRdtUOkdYhpL1DXQlESkkYC1pDSSmyyIjfUU7DY5SKq3oijqA6UjjwHDiJmA58DV1GuKbh5CAel6ArQuR8JGLvgDoxhzSLqtswSk0Y8bwjbuK
#8OsOCaNWYp07iXXrs4MNsWatmNq2WUeXcVg/m5Zh3b8/r3R/8LNNOIQwXWIuXvGYs8t1Cm60xpbqYc2uFcOmzI+yGrda7v7K0S1gdTcZWL+T7Kauvqwhb7WiAKqZprzbOq+gpMAFkAqqotHK0KQxzeSwCoWXFltWGZOQ1VnSaFllILUiAJUAUQHRepr/bk2JIaOKpNVlCVUOwLXKOYeiTlAYmPuhWsuYZVOXWaPrBCoCUIR8AkutyyqpTJOmrcIHUVM3DRClq1goS9VmCbRqqkp0KyV2xY0i2Lesp3LsiOQVSBqfX+imnoGFzwLWAOStqYFWjaaQADaZVjdU8Qm0wcL4jvET
#XtNhba9sOI9Zt77654lYdw+3HBYeK62WzEUO64tPHzx6+GgWZh78/FV8+zlos+N8ekE75rD+PNlRXRVYKECloAUsN8l8Jpie/OmtdZ3BnK7lS+Fyk6wN52QKLe1Q83UtXiOba6VicH3GlIE0B7AS1l6mq6Ow3C2fek2mXqYu5uam3lSOydYnXYNbKzWikpfisM7Tradfvntw726cep9N1gKq5dzi1gUO65cfPXz/nzZ6/+FP/vtVAKsPbxqvdgZY3012VVdb6b4KFIcb9Q0dqF1+KiW065qtghSKrjpR9cxXgdY5lULyEnQ5h7VlsdZZ97dOA9azz76DxIrDwsOtJQ0LrzBZ
#g+fPYf3v/3z6yb9t9Mmnv9xvL/NmAyvZWZ0FLCyRBazK5Yn16TeKVijIz8BKWmRwMpRfgUA5Vn4putw6LNTKq/P2S0ZgPfnqB0czsdBkbabbf02qKbdarPMdFuqLVfv9+95wYLFkZ3U2sCCXbJUoIFl1E78fCGcWwOXrXtz8+rqsw1qOM2G1AuvZl+8eHh4gsTbIWvAUSXWwwms69lsk74G1UZ3srs7bDysldBFJbxygdlGXclgLsy5YjoXAevr02Zd/i8RCkzWNC48WRE2Xtw/wXIn18R5YNwBY3r9+jO3OzxCeov2Oo69MV/4v4UKqsx3W02fPPjs8Ojw4uLsg63ADqMMZ
#V6iJWXuHhboBwBrGcRzCa0bW7yc7rP2e7otuBLBm3V6Qte4xc5rDevIELdZXPzg8RGLdu7cZGKLNiidSCjUja3Zde4e16vUAyw9BV7JsujH4MPSvS3+Z7LL2wFp0Q4B1+4VjIdVZ/yWMevJf7x7OyLo7I2saGb49WawDvMabQ0z3P/P12oE1qCJnnJFc+MGocLkHnhG/fsO/T3Zae2AtuiHAuvw2yQgs9FhPvvoMebUi6xs4MkSbdYiUmh3W0ZzsHdaq1wOsoUxrH4eElmVdTcfTkBJO3g+hv5aGMx3cTfv3/h5YN1iXclgncYXJdJ4GrKeoX/38EE3ViqyFWZPDmsGFDms/
#h/UKdA6w/FBlbuw9BsNYFiUb/EkjhEVmm2LBtS5c0OOSbilodYbZ+tMkWVZg7+TE9B5Yi24IsGad6q/eWtMVWOiyfhUHhUisdS7rG3FoeIDBRW8jsPbrsBa9DmAFm9nBz9nhuAT+f+ydT4jdxh3HCwOqxbLgokBEsAJW/3ggNBfdrENQLwpEhGI9N8WrwIKxK3KxDoZQpqWHHswG20r20hpSSIIJKrmEUip6yC0RTW9DS6BMe/r58NuDXTLnB+lPoyfP7uO9PFM22T9+3/c0+mk00mFhP3x/8+aPuYBoswElA79VIJyiZgnK/ZArWUkVywW1k6OE1ktQ7RcGHphg3qX93CGx
#Z844z55lZ8+eQGKtgTXq+ADLLtkwb66GwAKLiEXA2ntwc2vUxDJrhNaArVUj3b/45OOPZvr4ky/WI90PGVgSeaKHa2g45wOwJGasRBCMVUCh6HhljVf/sopuU2C+VvYSa5ZpCa15nZXEwAclh6ouKcE8QpetQ2Lfv/rM1V/tXjx34wQSaw2sUccHWAsclg3ngPWwh9ben7eMrlmbNTLLQOsafVYA64v7di7hnbv3/6nWOmSH9Ti5gzZN06wCNQAnQUwZSxG40+EUFSAgIigKcNoDa3gltcWZW6LD1BwEFlXPaqnUgTc0Qqlrlk9NJYIKHBJ748J3X2AXd9krL6+BtdYhd7rP
#+StzsikhibC1t3dv67ohFn0ss0wX/A/H9HDFag1v7V+t4a2/7MsK5cG+YICxnBfAwni14NRMg14OLIU2R9MkHEK5GQAGPAhQuqGug1wXgYj9RCpoYz8uWIlQR35YgOKxwtIX2AYl5oEfqQPA0o1f5n5YgYIy9MvQA1Vxek6Xm44X1LrmftSkDok9f/OMw9jLV9nzN86cOGKtgTXq+ADLdLwP5zlILXJYBlsPfrFlRNy6ZlNDY7TG9PDrHdYf36ZVsAbduntgPSxEs/TeKGi7sRyb0IH90bZgW1G8SAiIak6ygfZYL855KMCSpDG0MUas61iRMtmjR7BkmjI/ClmCnc8i7rJS
#l8xLApboiLXIWTotWJOzOI06OAAswbwwdpnQOfMTn/kg/TALmGg4C9NOsDDzfmzm17GLrzOHvUT54Nmbz51wYJ3wnzyPvTafzGHZr7VYQ2BqDjgsU9DYhhmxrg3IWgCt1RupzvTerl1xNAo5L1GFAqUykjquUEodlbMazArEMkGssiJ63ArTVFM8L6jNSshqvyQ0oU4KfVwn3h0WsKytUtZvSSyYqFhTMVESawTxKOszOM/TObFKp6xE35MaOesqVknPC3Tk0VU71UrNAYuj7jPMTV/pzvVByumUrunIpxBQZT3NDLB+comxsx+cp/jG+ZMNrDWxvk1erXZYS8aO2qk5g8Ha
#64PfT66MyDLd7AOyRmiRVu9L2Ov23d1X3ty1a7pXbeXlKBUggKIDdCw0AMYlAkmZjbsw2iSQpUMz7NvpLMU+nqV7YKQUVkEr/BqHVggAFOHTACzokjiKMhgv8waGoGFZ6kLLstiVODisBiDcxJh1CghSHYuxw5wJyTLhF07nxbpyWShgAFaKI7AKlNKN2t6dYegBlNzfZNSYZdhuOq7zm69KA6yXXmPOmQsbDtu48fwJB5a7udY3KPeJ+7AW7PdlbZYFlvFXgx7cJGJNiFfXjcUy3LLQImqt3vn59q07t3feu3Dult2EImxQiwCSpovDDDPOhY6TOKx0VOqCrswu9F3HwwqD
#RmSYZDzqsApjnmnBeQx5Pi2SaZk3ETWRWEVTDASmYdyh4GHRRWGsngZgYc38NC5GX1VvtiO7vMCPEILA5wgDsOoRWKBLVkmCkdQZEzoI46hzcrdE3eWeU4NS0LJQQ+/M6Cg0EN1aYpRC36NnI1HRhWCZ7tyw+VkYDCnhhTcc58ylC4w9++bGSQfWWt+OVg9rmFtjZvFcQqtHe3/ammz3X8oJ6WNSwzE33J6Q/rp615x3b+188OK53+3ObaQadLxJE2hkLctQR1xWPsRVHXYikEohF1WSp22ARayDVPGs8+suyJRfyTgVXMc+JiUvZAsSxSaBT6cxpIn0Rdu0jYry9qkAluPJ
#6YxXgEGm5RBjzFhhfijMEUxKOANWwRLVBqzUnFXQeD5By/UKHXheB2X3VTGM0IKQZWRaTTrpt5BQre/WkLNAJ6yhlyV0I1GKXsKcaNMAa+PmObZx9QVGVuvE8WoNrCU6KmBZjcQiLV551ADL6sG9yeTKZNbxbooeWYZcRqsd1vlLH7734rnd3Z0DW9VDG0je1EEqsYx5oKNKo9lI1Y940ILUWZqWTVTE0zzWYTPNkzLROstFrKEJJa+TpIq6IshBSawCEVRTHkZhUiRaosxiP3sqgCWC1G00mBh4CPvGhjoNYGVK67DcnjGuxwlYjc82mUeVNXNbwlCEEDKPhR2YXkGfMebk
#AIIFnssihZXjuNz3tHAcL2Sx7nzm1q33uZ5qAhaJXbxKBWPP3Dy3BtZahwQs67DG0o51Xwgs+qVwcuWKQdb1Pi0kl0UFMYtOVK4E1s67lzbeuEi82r/zc9hNdRJrLjRmvAqUCLTZVL6LRRGhlLOO9EbxsJwW1LAmflV8Oo3zOtRTQSjiZcUT0BAlKJFu1T7ygsKCT1HHKX27pwJYPqZu1iGiKj1uB4pAV5TUzpTQ5jXWeQeqKhUVedPlLfRBKUEpWVJtk9eg2iKncHheVkXRosSa5Y0Z3YVNUZgX1PRYIQDaougwi7PEG/l0YYMi9tzJ63JfA+uI9OQDR/vQUsqe54C19/DL
#h5/1FuvK1vaQFJrCOCxDrNUO69aHr589v7O7s38jVT/OOJcQ1mWaxiLIY1/HQc6TaVTJIM1yoEbgh4CJ0+neYRGwYgjizMs0j/Kw1BVrpFPoLI/THlghaHJcQZ5WEMZplfLCT9vg9AMLOqFQhF4QBr6fIygrxMclaDDHcIUUaTABji2H23DgB0eN4wAHNLWgcdbUnn9rN4YhmeAUzCVca7+OR0o4GCxrrZalhI++fPhfkxROtrZ7ZI2fHlYGWas3Ur317i93dm8f2Ei1yvMKQYmuyQqJIqsF1HVeAogW2zxvDLCEAGgqOgRUHZV0p6xrUEVWo5KVgqqFKitNH7FQ0JVQZ0UH
#sshbVRR1LSuom1M/DguVRGyKvBCAc8/Ysi9sIMcLKceWczU27oGFptI+aJ9X33NOidy1FuvIHRbJ8sp2YY3RHLDMQjOzpHCy3auHlTmG9PD61wPrfbOP6u4d4hUB66331SDUGvuTAq37K0SFQFVU9lUwNKJrGA5TStAIQPXmvmk8mgRAUzOYgv55jRTh0zDS3QjMH1Sqwxe0sQC1TLFzWuSutURH77BWLIv1nf2soqRw7+Hevdcmlykr3N6mXwvpc/2x1Vo5l/Djt2kcFuHK6O7bH9n/wP2BtKE9z2uunbS+wd6Vo4M4ths1rNL/v6a7+mYEejmvSufUyF1roY4eWPMOy4RL
#+rAIWDShsO93f/Xyq6PF6plls8MVcwn/TnMI78xEswn/tl5h5kl0rHbNkWqZPndOj9y1luioU8LRYS2aBP0jCyyrnlifTV693JusbbJZkwFZI7FWLC/z6f13RmC9c//T9fIyJw9Yy/UD5/TIXWuZjt5h7ePVGI9aBCz6Pvg1TcS5TD1Z25QXGmaRVgOL9B/1j8f619pfnSZg/dQ5RXLXWqhjAaz9Q96Hwp7mgbVHx6NZUkjEIodFPqs/tobP0pTQ6t8zre3VqQLWH5zTJHethToWwDJwWrSt6oJxWCQzQ+fe5PLl/7F3xryN21AcL0BAgIdMRgEvXjQc3KGTlwJeqomLewtz
#QNHTeoCKFgU9ExnOqwcuGQp07FB9gAP4CaJds7a+G+ihOVRzgOvjY2Q6OjdCchefz9afEkWKFJM8OD880tITOlk/IbJwp/V3FC5m9THdTxRYX0fHpEH/9PPe9EBgtWP53fNozvX6n9t0dfHyxXNMSCwv9LT84nv/1pzTBNb30VGpHV6mjy/zZELzPhhYLefqWdifBWCtace0fvtmsfwZV7HIx3I6Jy8Ls97Dqk4TWL9Gx6XBtnpcPa0+INZZN7BCcrrnWcL1+t3b3xfL5eKl87DIySJoEbIw9cA6SWBFR6Y+RPI+NWhrPA0a3z8ldBtl/tAOL4O8urpAXq1Wv2Hwqx88r9zm
#dd4D6ySBNYmOTD2w9qnBBxrFE694PCBgtbVzStj2sGg++OZiubxEYK3QxSJieWSd+5lhD6xTBJaIjk09sPapwb3aPSVskIXbzinh2r84h6aDCKzl6o/X524Vy08Kg5fVBSzY6Fge7OvQ3oG1fwvn0dGpB1ajwwRWeKbQZwFaHlhr/yzhhleX6GEtfkEHi1ysbWJ1fEsIRm9kemI9BbCChfNiPxYeRUenHliNDhVYra8Kd0VrWK9x+cq7V0Ss1+eOWA5Zzx2ycMfU4WEpqTdSqur1qYFVSqU3knofxEqi41MPrEYHC6y7YRtaHtY1iu5mQBGxVrgtXj13xHrhde6JdS+wQCu7
#JaXhQcEFqNNB3HXUqc8FLJC5DQJpWhZ+AsnoCNUDq9GBAuubHR6WlwfWv83ylfOulqvLxV8LdLEQWDQrbNQFrEpWUMFGWEWFeFhdsuCy3W0Au+vdor6PEtypYNqDuiKOSrtlX2sUVKSaooo9VN2WwfbIiUUfK9YapHNQtmlnIe9SD6xD1CeZEmLavq3h3d/NdPByhdAiYl28Qlph2uLV/cAqJWyrkmVFSjlXdhO4yp1sir7SdMuhKjIqhkhXPrcisWUZOkMez6EZ0A8Twms1O9XKwqYzW4YRQ6+mFDqHGu5FbKD05dKmAmamemJ1A8soC1sqJNDpQnCeQxnMSgqmuR0jWBBL
#uNtZZvEYmsJl/tpiVn17+5FrfwYpC+VWa6tCIzA5ZtsNbDoM9ZYGLDZMTLEde8gRHt3VPbC+TD1+0b3tYdGd7teOV1cXNBnEbYXQIi1oFQuBFYj1OGCVIy6GWQ21LW0d4om64KOuXs8KSwxi3EI+rlDYCKGHq+caKixSC454MxMWbO2qOBR2AsBGJyzWM1NXNdax4SYVN3gtDUO9gTrR0HgC6iSvS+sGBXeSCpiBmdWVKl2Z6vWcQ2xqH+w0aP/AkruAZfVQ8FHuzEB/AVmYbO1NU87wZPPnY17Vkt9YtJIy1ME1WbKMa7eVJYOglcr4R+Z0pgYswmNEGep/yiyU79ZwBMbM
#mBpcRkc9Ya4ShmH+PBXPpixLqDgwI9eSx67WA+sL1CM9LO9Utd8B/dUagUV3X22ItVqif7VYLf6kVSyHrI8EVmzep9NCiqzOEglpASa1OhFVmakkg3Q400DvpZ8UNo/JY5hzQz0qKXlaQi6NslWaZNbweQElqOFUK8lLM+famixLjE78P69IdDac5sU8UVZLIeJxZhRIxVM37Fwq1yujH15YpXAgZSWfY1nORSW4sTlPckiG80IWVvN5aXiiHbAmOqtAS6hIhwWsuH4/E7mcaxBJXqTu96wzZy4pEw18yA3gxVxIbQvOTTEZpWj2XJuCOoBO0sx1wXaTglKCGwAc4Ds2FNmE
#iTobMY6FAc9iB40k4xGbYIZ8GafijE1SMWQsTsWIxZMkHTFqSP9j7wxeLMftPN4gMG3CYw9mGR/W2Y5yWIWBHFawh9Vh8EJGCa1kYb2QhdVlyUJEDj0qGAiDUodMjnPQZY7JXeQf8C1HQ46CkIvJSRCUq84G5ye53O91T3fVUJ3K1FS9r2zZkn7Saxv6w1eq9+wW1aL0GKJsDBt4BQPKpmMIUSy7hnJWxoXo8kG8QW1fcdVfASt/Tu2YFHUGFlH8DKyvoW4BrH0KuGv3WRuwyvLV57vBAmsF9urzy88uLsBiFV6VdHtgddbjwR64G5ghmsqFc0dMz0PLVKtNK8YANMGByQTA
#AuFhcI7ovg8t1Vgt/aD6hVIpJ6IGCsGuYxPF0nVCdmY8CN70srXBR9YrGJBPZlDdpBuhKXGKLh1VrYy4Vw1PPkxQzeduTJyPbT+qTvU48lbhTjISlZTdJFo54cl0UowaynN2WK6ziQ1xu6j7BazOu9YOjRh7oYntXCJaMUOUq8XQjgNczDxPnZAHGamUZGTY6JZPTI21EK23LSDBRB/ZsJgu9eWGDFhRhyhnvmVB1FLSsVW6Z6hC7UDGHk9UHBBqp14cmO/lhIjvB1/1sddjRlDfixEZ2VMo8MDr0bLAkQX+Y39AjiJEkuyAUw6IVT6ocRxJ1QxkYu2ENKsHYgfkDRsVGlts
#iZboroGFTvW1fCXQvdPtHNZ3tg0EhdNX1f/lz5lX+98Hc/oc7NWW/jevYe1zwnz47a2mhB3uo8YpdkxibmjCU49l3/nOrZwvJE8Jo8QTJxuwAuZ+uYqwq2QRe8nHLsY0tANvXPCJ6pXIVfTLItnUhQRxTCYfexgsEpdmAwDTJC2DWBVL2KxDb6EoePJzGBUlM87AWqmDxpSIEXzVeJmwD3poxpEkjyeqlxhmKLuBBzwLMWN/Dx1WcAeMh8T7dWwAUFoMQH/MJGEOx4VoT9Lsk2TL0kvTDOLgdL8EMi5MQUDClg9LJBlYvUwGJ8BWIoa45QcAHsIDq8a6iZLPfHANKq6KOdXN
#tDgjz6tCH0s1Q8gwZqAOwlBNRTho0+Sow4jQSJFQOAoRO007CxFkRIeg+FQwRHjE1KERo66fhmbMDqtj1qIJAxUr12rH9XTXwEIyhbgrJLVXv4lf6Gv8orPXdf+AtRFry44bOKyyfFV4dVEScKqsuUO6/OU2J3xHh4XtHKOm0XdSKeeJYgvrtbITcYnziMcMLNoRAqAowApDZ3sGEZ64MFKIH4QlaU6CaGV8jpaJ6sRFSopNeIa4VFaQo8JDzIXedFb1MXKxqPJq1oEbllIGVtRYcQDWtAigpY3YxUSNEDBUdMRTrtvRkgjAgm5hzuUCrMlR2adyTfcLWNHiaY5RiGQ7LbU3
#bBCpG5QaLZkj0SOJs8+XnnqpMUTM+TpwvmWOhEBMr9IGLKYWixPLRU2m3wA1tKae1WPVetbTFrFJoBr1jhqNOu1qBMSSU+twRpUmCOmeKdRMDUIHJ5hvUT/xHOQQgiAhyUR7ipgaOIxDDWrnntEWIrSiniLHDBKW2AwsTclIlUFji5oRgGUUZfiOp4SIJXoiEjkq8ZRREGvRSWjrSiMSmeJvFnq6Lcw9bqTdDKxnb+LVm7+K9WT/9lVJhVgZWIVXoJcWC7ZbO6zOldc1x0i5Ny7xg04Dmaz1GAp9wtLPwXYhLn0/dbmD8VRoAISdsQuRN2YZ+tgN1pjOlT/lRyIXopNpjcM6
#Qw7blB3WbKaBJDz4zrgGgJXiQGZFs4kamG+0a3nySdDQ49SJsQVgicDJqLrA+QKBDrvOmcM4ttZjL7DTtrO2zsDqxshaG+aiewasDjolzpPv1GSmSNoRkO3NaPEcifKt8RDUGtuoqTWjiQqPM5A9O6wQsFGdUwcbfRJk6tvU41F2gbJWzcjTNjHIq5HX5EAa4QA0WlXONLj1HUINqUcqxpb5io8t9QeuisNC3dzQ1JLDYBA4LE+qESOh65k0pKrdeEBVBhZyoib5P7ynbaRoWBiyQzXJZkKaQlfjUFCN0YAt7g4dRncMLJGd364KGYlqqG3SWjRAaRfCq0YwFLIrcOyNQs//
#9VsfffL86X/9y6Mm1m2/OAr7F9+e8wR4tamYqzwpzEdIAK3Li4+zxfoQoLUh63YOqyz5WhHmqSdsjI4BoAZCzczHpGTS2ISohuiD5ROfQT3hfo8IwbI5apkcIzIpQsq7VIVJwoaoKZVx5DPExcHE3Im5qLE1mHNnhjhPdLBD4i7pIWnMew5UmxgVIlrSc5UM1lFApyThXMBYQWHRuyjoxKcALT6XRy0DH5PEcb7SfQJWcBzyqFQMjhLuo+Jx9vleQ0MUJgoyBqjFgg2LJmQInvX5LkkzihC4jQIP2WFBJyp47BmjLk7/Y/mAqJOSIO7axjhVcaezG2qNGfrWWgbnUC+qarAG
#WCKsIYj26KAyjvgo1EE43aDNhgwdogJRa0WFlM6VWKDcv0TTUUqMOnNAndWSHSTipDZmEGgYrKrR0KLBGXLnwHJHJmUYDVsRd2zVLZD1OA1E3apQDUeztqd/MC1tW/HbH1X//v63f/3db378tHrEuhWwdu3A2vXkilYvgFfArE+BVPsSVtapxcrZbYA1728/hT3GUM7mcparII+hNJcMDnsjqBRDCfOhlEElIuTtqrhtIew9QwwRVGrgHA6l0vuUiMyRW+seWzr5sP3D9o+AveTHoeKcqDwuud+j72FtN69cbrlJr97hnOeyn5eIdQz75ZU7swVMYRnbcb9/iakFOv0fAlUl
#q/J+LJUDev1rDXteTqB+L+1R+1Y04lIL2ckwpbSPXtLJEPvwdw+s06KVG7AQ4Enmdbmuy4yq2q7JwIITnIFVd5m5CGqhd9tWbV2u5ccfQO3TX7yPfvb+Y7ZYtwfW6csoYC/AerGttmdeAa3AYAGqYM8Gq1is/waD9WGhFWQ3f9P9RFB8XR7SvO03vgvPH8/eHubfXHtsOB2GEtyHvW4P8W8exH/xkyfCju1fDbAmA6DZNcfJhOvuMOSnfQnBPJS2PWCTDxbTTsb9zsU+c/l31V2pRm1eZr8D3R2w6gIsxJd1DRi107qmuls16mG3q1zWRFEDtTloDnrtM1+ffvRNVD39yXOE
#vv/8DKx3dFiwl+xJptWLzyFlZF1AKg4rb69arJKuX8MK1sYTWXO/ntcQJjvG+fbybg7zneuG3xKO8UTahfnL65rLH+0UTwI9ZP9c3ZlQ3VVfnW4GFtq1Awu0AUuKmqwOEIUPrIaabrV5SjgRmgBgpquhBfl1liQD6xufvAes+ikM88GPz8C6FljPrsfV61NCYBXwChwWnBRmXTmsy4tisXaPBel6hzVr417K6PmeKcR3As7fB1fXA2vS1r2UNmH+8tov/+amfP6D6i6Fqq9MNwPrcGxBdjgFVo0qzFJAehUNQni1wR8ysDBCYqUINUStPQCrQ6XLN34OwPru+2dg3QCsZ196
#DQuOBVhlQlh4lfeLvO8W6xIsVibWBqzrHRbI2Zdy81l/a2ABS9zf5Yljv6oetN4OLL7GdFRcxSmwKrnEsM6oMeuqAFgpNwOw2gr1K23DEhIAa051temjbyH0T/8Gnf/ze2dgvesa1v7TnDId3Gi1+SvIIC/aLNaPMq82Yv3w/MTRu9b9eOLoP1QPWtc4rLHpjmrcKw6LwF7FkFfdFQBqVXYlCIDVIaTXzi4t4huw0Nbn+fcR+t4nFQJynYF1E7Ce3eyw4HA6JXzx6cWLDVmbPtuQlS3Wh7vHOj/T/a51L57pzqqHrbcDq5+b9qiDF5k0R2AZrFePtGj1SgBYdVwwAMuzYR3R
#uLI+vgKs92ARKx8/+Mlj5tXNwHp204TwdNEdULWtYMG+0QqyzyDtFuvy4x9lh3UGVtGjANb/Vw9cbwMWyCzpqMXWR2AN2VetynsEhySgRiG8eKSTWlbXIhzXSa4MTWHvVBawQP/x3hlYt5oSFmJ9cdEdrBXgCjiVT4BaL3VZiHVlscoi1vnNz48AWL+vHrreDiyEDs3hqOpImkMNrXWNcmUN+1ZTNzDAVoa81EHAcTTIHvsvc94VWK/8ovDosAquYF5YHNauzCuwWGXZPevssB4DsHD10PVWYIHQqV6p37LTx3/tFUcwofOPof+mi+572g/ZYQGv8g6wggTces1gAbKKxfrh
#2WGBHgGwRPXgdX4e1q57CqzvvPWl9U8uNmJlVpWUVQ6XV8i6sliArPMa1jw/fGD9pnr4OgNr1z0F1q7X/VVxWFcrV59mg1W4tetyS6Ari3V2WPPDB9Y/Vg9fZ2DtuhfAenbDr3Ng2w8ArOyvIB0d1qvIAh0t1k0O60/zH/9wpT9C4a/snU+IJUcdxwM/aGykQemAjViidbEgqGCBoH2IrUKLNh7SgSB2vHiwFaMtCEEqggfX2VnypiYLsqMsupEQyj+HqBsLvYiXOuSU0lykE3IohD73+cH6q+rX894ss++tyURmNvPrf/XnV9W83+58+Fa9fl2XdtbAwqC+to7w6/3Z2+ei
#d4FdAmu2cwGsYIFbu9cofGgSWN8LAitIrBP6akbW4/4dMzsV1huv/P5Xh88dBvvl7195vb+0swbW33/788OVPf/Sq2cf4e9G7wa7BNZs5wZY257FmvcALORVUFiBWriHY82syY5QYu1WWK+/8tzB4WJlh4fPvXJSY9n+fu0tD4MejJVY7w2sN/5x7fDgOMKLX7925reO3hV2CazZzgWwdgwJN3mFCmuG1aywThFYaE/4R7F2AevP/q9ptoODl1YCwA2Ds9NCqbNhej7P5uYTlo/9fdgwbDQ+7mq4+D8Jujew/v3C4WJthwd/e3Mqd2f1qdlbemYIYEernfUrJ7ireEtvqy4v
#gXX+7f6GhLsV1vwtoR8NzszasE1cHYXH3XfOYT2/mO3Z/cXBtedXxVqGF5vUys2OQ6sQYQ7P68ba9r3VIVlXc+GW5YmHrh3sKm2VXHXlaulW9RdWa90TWK+/+twxsPb3F4dX//zm/PGl24Ks4e6Ce/nWUVynp5MATk+HLNmxyikAQkC9v1AOq9Sp1VkB3qmE4uTNqwxOc2cMsE11CawLYruB9RHcd/ye8PhbQi+w/LAQYRX2tcLa4BVuXw8Ka/sc1i+vrhTW3vWbi4Orv55KLaGccOsK6bwScNhqzLvR2ZEjclY6ySnohqFjrrdjS6UNmgFPdmjl0Pt0j62DrJpPTY0+uHt2
#JZzkvty6UqA77rYe+wtqW4B1debV3s2bi8OfvhSA5VTCKbNuei9rwFFIhWsIRYhxKAj70CjE+aoePVcxdbKCuEthpV7weqxmICtDZiqt4tlnupgyLjPYfCfp5Dx7QdlByNMCTggkmHamfSVvwJC5SfBoyd3rt4Zz00AMpA3dXwLr/NvbVlh4rBUWaiuEFe5hO01hHeE+z2JtV1i/QmDth7+m73/s6RtrYOmx5/lg7KCFdkbIHoGlpfML3fRSOu8zVDR3CCyf4UWPXsb1WihnaGWNcVb32kgzoLtzUq7WU9fWu/XYbuxJ5wT2ZXtrtLCuJfKiSqwtwLp2sAgRvvLiY584BtYg
#qRtoE97Qp0SQqUYPRpjBGjOHwodUYUh7p40mNdZh1hkr1aAkxlAKO3zR0jhGDlAaoaUJXhgBiCmFypAowUyUpoT1PAZKY+9EWALcEWKLBFKWQpxm6BRlMaQp9sA8/khWtpD4TluZRdg7QOSbQ4K1aYT9yoTFgLdWBGKWBaCleEUXzKbIlDS4+yqgWV17D7xDTDO4BNa5t93A2v1KrLXCOokrPDZptVZYRz9+3BPrdzuBddPz6kfv++yNDYUl+0FnlinBeDUUOa2WOStIOfIWc6wa0MlQTdWIwLJOZmmjWMEkUo50XUpEWY+SDAXluua8cCVnYrBjWTmSc6KdRWAtHe0q7Hlk
#QmUFZZYnub6g01nbgXX9xv7iym+efM9jNzaANYysbQiTLctzRcyY1xojqEIoTB5CYfOctgM1Y1F1CRGa5rQYK1KQIifl2HDOvyjGLtNZrKSiEINUXdJ1qgQhJFFjm7adrkDqrhsVaSafXAqVtEvRjpoS1amUWlVBFOsM6gasED2H2nS2hUaoOrOujloha+iEIgBUAxtjImnfag25AE1i0akcYqBStKBprKUYCNYbCZnsFINWd65GB6JAqM7lcAms8247gfXIVlzN55DwCmtNLNxn25xyP/IbSqz7UVh737mxd+OZhx99cX8DWMohkAzTZT46zDdk5MXSEJOLjugu88hp8jtF
#uZyGhGV1h5Wm4KO1JV/m3Z0iAAvbSCJlJki37NGtqlwm7uTViMBKC5o7a1viuJBZPxJp2IM4JLy2uP6T79y8cuvJ9z7x4t4MLCfTgrGhYqPJOk26vHHUcoxgoVMzUmHZOHVbMeeBVS65XLJm6Yiq+J02Q/5grcpppiDWSdNChOoJTAWVTnNDXAbAJJIhLg2YEhKdxI5OpIgzyxITgyKg66RrsyGBCDywmgYGCoVMbQJtB3HMHRQtFCbjPelDc9BpOdKi9o0M5QLztUxLA+HNnxDprMaGPaEuAou8TGpJTQSimYAlGyjlJbDOvf1PQ8KPnD4knC/THNaaWOG4ewYLd7RfPI6T
#7jsV1vUPfeqPz3zg0Rf3FieAhcBxTPY56foi52TMxeCYykVNcl4YBBZLeUbGAKyhKAfCOW80zxkfebtEYCky5M2yJQXPjaTcOA+snpqxLD2wSCsGW3AegMWx706zC6qvtgNr/8bT7/vKH7+JvLqyWAMra0WPnB9llnOuurzLR8o5byVzA+809U4+mmwVMdaNTPuBeV37dWYV7RtW/IcSFSGwBJtmrxSB1nSiiXLbApeQdEJqUBRSnQE3wpOpUO3AEEkRFhshRE6VbzoprEgnQCQXAEUHrRB9VHZQ2060CfPNY2irpqxbRhSAYgFYrRai9v/JG1uAztocQBImADQRSsgCe4B6
#BSzBgV8C6/zbbmDdn8IKp4cCrfCYtlO+I3xqGhIGibVbYV3/yQc/+2HPqxPAGjSpRybdsqMtXYrMKyyZuVx0bDlaP21MlNJESIrA8hKAtnfcUBZ3KrbkzbIslk2GwBoFHUZr+2VejhOwNDojsFq2dENLsU8PLOYcFZoO/QW1rUPC/ZvffPjzH3gMebU5h4V+A4JIE+PFJ6NiZO3SORFWfjYhqlV+p6YDkSMrl6xb8mo0RFdVWD6WaaI/7mhmIDaJl0MJBGDVAiI/q2U41VAqyC0oBolJIQZZYZ0lYFliY9AUdI6lTAWCGAaqgYFB3aV9ArIlBsgAhYBCAcRxDKry3g6ppoCu
#gRXkHUR4kD4OCisbMyYBTNb6FtxGoGeFlUOu4B18W8PlexfOAbDu+qbwodNodXIK6wh5NUmsr+4G1rM3nvno55FXJ4BFGG2cY6qhrDGUcToWlJN2mXdDTlnl56OKsR/rQq6GhKMkjElJOONjk3aGYJuhaAdXElZYLJWTwmLaO9uwDr7TDL0QgpI7x7qBsQdxDgtnCG9960NeXyGwfnYMLNvboaoG1xCWm7Gkzk0RRGDxdmBUYwH10ayznFTLOhWGMlovq3rZ5Qisvqg6y0CrTGWxVIpABJJALLUqUyVFGhtBtJQKJAXoDBNKep/GYLNEJ1A7Qiy2o0HyQNl3poqsUH5saDvV
#REoJE2euxcaqjuXUPBoKUB14IEnGO1AkVloVEEOuVe2zWreWUAGYTrVSHDrbaU8uIt8ZhQUf/dKTs33p3b1i8/8JWF/45CO7aRWOtcIKuPp22NbEwn09IlxJrL/ufKzh2eu3bu0tNoHVG6XsgJfeKu2cVT7VKzP0xjqndXCx09msHnRHL+Oc0ejqtFm1QZ9BK+sMHpObCWc8YcK38UUWM3jG3AP4LeHV8MzIrZsY4VlhzR9/io+PTUiFCG6GwhkVoql7G2Ia/gXQM/j0f82SOIY4ixLESJZCFGEKLcuiKCUxYBUkWRyvSmNfFlKJLwsJiAkemEaDNI3jVKUZekGWRr5rrMIu
#wHcJc3MsijGVYArJsXHzGL18Fqs1gVAPsa+CDHsOTcEXJWf9Ar9P71+5eSuYj/Kjl8R6p4H1/ttH3/jMeu4KU1uIFRTWD2ZebQqsUxTWbZRY24H1wsHqkcYArMULq2LnXLj4lL/iNiXn65Saa+ZG4XCzpztRvLK7Ei5sq72/oPpqG7D++fNDH+C9/RDgw2urB0dPhm3OuxOh2IzmyTAGn6B3Ijw2H5IKyY0shA1t82mpUD4dc3pKQmoSmNOrrmF9BFs3hs2bzxegXSEFHLvBcW/H3mcLLHj46b3F3myLK8988MQNYNcNYTrtMIBTcg/um0l3AOvll18++sXXPvPI/TzsjsAK
#tEJcTRJrA1lPrYh19BTyapZYW4H1xl8WhweHk2Fi8afLXz+fKbDQfouYWkf44O9n9UaMMnoHLOZx9PYMkrIuorOz3cD62JW99W8JUMx+CuYawIPEKbmbKnN+vUIsiaN7+2Aa0mxdsM5ByuMHElk7gPWHP7yMdvTDL6PO2mJrhTWPBk+dwnrqaMbV7du3j57YrrD+9V/2ziBUciKN4wMfFFv7aHYgLISF7GId3AwrOws9yC45NTJk1w0M2AcR4lwUjMLTHBSRIAjSPh2mX+m7mAHB5yBDhtcHGfpNeRkPgjl4i8qARE+59LnP72BVpasr/czrPJkeh9ed/+sukq6qwKvDj399
#qfrqs91r7810bffT71pgrXrz87cfffi+GuHh8CBfkSK0eq3GMaw28N0MrH/e2pnvJdi/vnPrSWUF+xFgSIxeBIs4ArujHZLFBGSZCWhRdqU9MaEfVIHlhoAlr1jYsTFaPzUB63DEmfUlZ9ZLl59YTN134deL3c+VtBJlTQhLr8KKx+Lz+nJg/fTD3YPbMx3c/b7l1WqBJaNYd24rHdz7MV+R/og2S0uAdXNnxqubz1/5eHBzBizALLcAqFVN415WMUswtfzBYiIgxwyYz4IBJMLwPPM7RD3o+6paAiso7xwGJuusocdqdFgcWbI4HMdP8xDWhbpMyXodFmdViasFf1XFlXJY
#nFhNKZJ/1mrz960cWIJYD2OEu2jD1AAsHiIc7L/whyufDJTDgl7g+QCJaffBZjTyIfBpYgIC/ygl3YT1gdDUMRh4IWZ+wqu8hDnQD0Sj8CixzNmL0d60cNwkyHpgRCzEIIHFH+Di9Cik08RcP2I1Oyz5iQ+5eAT+8r80pfTVPL3My1WHVWXWTHpKKCaFbU73Bp3FFMk+2jQtB9YHn+wN9l/aunJrZ2cOrMg2mJgSOiFkDkQUWABhAMI9EbA6Zm5EHhgW7aUdVHjQp2Dhbs4bYjnZMxBzwU2B31AXvLzTzYB3iPqAwQ1QRozMchhYzETrp6agO9coHnHFJbi2n76kU4wqaYcl
#iaV4pR2W3vgskCVx1QIrX0dgfYU2TsuANdh/5q+DW69wXg2GClhgTgP/qCuAFVgJgBNBQqBHRWViAQmjqdXNfGQWExPElNBMcTeiBQp75cL/MrrFTMAQCd8FODWzhGa+AJZPppTmxE7AZOsYdm8CltSo/Csj8G8/d1FPBI85rIUZoX5F2DqsWq0jsP6GNk5LgTXc+/tjr5wXvNLA6tNeL4wksIwUg0chscGNRCUzcU4gIwBBZCRhCDi1oEtJiqwcQqeMYYGRGXKZhwSW54vdAoyUz3Z9K5XpdTYWWPHhSBbSX41iXn4dc5eljk9Vklfn6gxWNYK1PY9gtQ4rz9cQWP9Dm6fl
#U8Ldm09uib1PGlhY8KhTGNTsRUCTfhpJYFFeyW+tJPCnxPVD32QoCVFB+1nXyPrhVNBJPJVFnX7qMU+093PLC6CTYTfth0Q4rBAo7QfgMMBpaKwfsU7lsG5IhyULeTHmS7OeqNmec44bLI2s+kQN0l61U0Kh9QPWu2gDtXxZw/Xh3lt8lbsGFnS6vA/YBsEGAeTYbgR2B0wiAGS4puHZpEM8B7AN2OkQ4hIA4hEbEUP2N10DbM+W17hHTAuQjfkvXVlJeCfew7ABLHcNXxM2AktrJL/xSF7EV5+SkNK8EsB69Zi/uspZVRdyH7fA4lo/YP0JbaBOBtY/Ppak2it3awz2VdAd
#6VX9jmlmTnVNvqxRtUhlXZWlajJrI6Sq5YWuXONj7n8DsG4IXklkjUpkXVKgUh/usI5PCSv+qnVYx7R2wPo32kSdDKy/vDWQq9yHUoN3HgN0TOAltLeOXHn0wNIqmRWLWNZFvZNQTglrcLWQanTRYbXrsJQeEbCKqvIH1otoI7Vk8zNfLTpUGuw9W9O5TTvzUIElHZYKZsWH47dF+F0iS74mrATda5K5bwtknd5h/XT/3hcHM31x73670n3lwCrSKJyL5g+qFG2mlgBr6/JrA6XX/nu+RdPDB9bXdQZrziyBrIuCV0KP8xhWXcT9V4kaTuew7n+u9xIOdz//IW+1WmAVLGBZ
#qkTD/AFF0GZqaQK/rfNKW62V+l0clkZWVbHkViyK7adk0F3GsDSu6kNYQhpZDdkarlWzNVy7W5kVZgvpXnSSk1oVk7xBqvfpdYbyzSxxWGE2KeaaUFrkWsdGWJVKNaPuoRMEomiuaq6DmusGNUHiYQMLtQlHG7RyYI3lppwajxXLK+Gyrl5Sp+ZogyWhtb14Wo6i1R3Oqzvj8TfLHdbtD4e7aq/77kI+rAlHUCWhXsHSWak10YmbkihXWkI1xoqFzkXR0OOsZPQ7EVgFE4cuKuVFGqpDY+UIZ8niP6tK3T1dGDeKTpKJeVHDGEBgdgDVS2bnkwL1xZauxSbUd6tASmdbWSG4
#2pzuj1TNwNK4qp0XxuJvfIPPCy9UF45qVQ1WzZSw8SBVqf09nXG0S2w7mOQkUocxi4NUJ1l5kGpeqkgJLQraE6cMRpaXz1VQVssfmVY5U20s3jlyizwTd4zW9OA1JDkbHmsJsMJJoaWAVTBi2106TaxUNyWs4D1FqZ/Kx5uXjjcbtz+jk6QSpBBNJ3UfOYBRnTD0QlkFdghgUAM6oZ3O24JN6wgERogRuD31UDzPtmJasn0LrDOvUzmsemqN9L6d+I3/PK6nhPyrWSV5pQPumlffjJsPUhW6vrv3/zf3dE73kIVGn7OpmBRFzr/F1Imm3BQ4gbgpD1L1sTeZhKTM6X7EW01y
#UYhGU5kUU/SWZk0+oUSQqM8F4sDORWL3sof/C3tnEGq5bt7xgQ8MbjEteGPIEyXaVHSRjTah2lTQYlq0iqBQULt2SxfaFFq06Kb0ZUpSzRtoM8M82qSEIOgsHsNMla4ShjcmvFVNugl+IQttvPb6wESWj8f33HPmnnmTmze5d/y3r45sy7ogOD8+6Xz6PjZ2qc10kf7h3Be5pcAaLHJeliayKUSlQehJ7CR02KcxSK36kTXTRdeFNJ5/tHgPvUrp/MqByFdz3R/mc56uDYVsvbl/c77mDaR62VfAXlKgLeT7TgESsFI387lcVF1so+T+cullDmKQQ9QGrJuu84vu8Xzy7DV6
#mHiVePZnaUp45NSweo1eRNaThKzzwPpW9BS++93f/+DDNQkFdsNoUOCuZVgMghAzMs6wHmkzqng1MScQTdohJVI1ZSkDx6zrOSZtU1RaNaNjQdbEG4KbURNsQ0Sc6pnAbKJdw1i903ToOCHWVyUPDSF6qAXFdmwIVqGvMb+tFtZgcQg7QXveW4p1zwj1gQhCXMB+EDhexUYSc6w9Z0I1ohk9+1vmHAWpbAnAayhNxpVuOWSNb9qysl6D2nmcG6+g1K2cQ6mgpjEegVI2585JYBJyU4Hy2hTUqo7vAxLETqCRmQahtMeArDUWSuNshZt4lVXNvs+qnYAlMi2dLYE4YxsQzpMq
#DA1w5whswLrhOgOsBKVzmn8v/Ls/mS2sg8Ayx8knnsZjsbDOZ835+MO7//W1D75z/1IiVdQSV/PgOts1eKSk01Vg2uLWoC4ix9CXTKVEqn3gfOR1LIPtazYSOc6JVBluHbYOOWQ6H7qxrkMpe6SGCCzSV97QkfLYbSdpMNhb1GHWKRycd1UnSKfLG5JG5y2AFZ8Z0qIeN53v7DSCVd2nvKmS9YLGIdLIu9L4oglcNnQnOfIl6cHaIs9AKqj6THYlDqW0GRvLEmWO5y2e4OO41ICm5PWegHGZstCajHVV2TJmoOjK2udkV5KxoqGADIQGRzx4XLagfSYc+DrTDpzMuC+7jL+s
#mJJm6nMBFox11uisp7lvAOe0mzohviRdDhuwbrbOBvCLehjPZ/E4Ca/HS/n0wV9MwErnUei+devzyqs3sLC++o0ffPdrH9y/f/cgVX3wqCPOonqyhggaqR6HlEi1oiQlm+dIYjLqJc0XwhSxQTJMdywlUrU4JVItKa2cxE3o94lUd3MiVbJT1NCA2zASq9lOllO/1A4Be8dZ6agZbvGUEHfTGHS4V0iGXjLERtwOLe5wSxHFJHQT9EemHQ5jLQPq6NfrYFxfGApZBlJC1U7YAMMMgcxXudKDAF8WvbW9QG2TVrNcBYYB8eAINDVA3TANeVtqCuCqVEeQAXLMgGM+qzw0ApBH
#PgNiC58D+Eoz2dSKxT5LSMDKQYnMF4CXpKtU25QlWgbjumoD1g3XWWA9eLxohdfrNE8JT6b3OlrDisg6B6y7H3/jt//mDyOvLmZ+jlgZORuJGQdBNOoNGqna9ahlRtH0jQwtEkIib2Zg1SPWQzcIOkoyUv2SiZeThaXGBsfn/dhheZhIVZNhYIQHZHcD9g1/KenQdwHrXYscch3ytNl16PYCaxwDVh1ux57Wko6CjsjtLI5EZzJ2kQZ1N2LtSD/UYse5AGEgy8GQCViigaoHpQA8NgzKrrASrIC2zLo5KrBoYV7D0gxoyk6oGgAlqYGiL3QNeVcyDUVbTc1tW4NqG0AJWNhV
#bQHcZl0VmxXMKmRNOfeZcrGCZdMzZrEHUKrqCtRD3cx5XLc1rJuuM8Dae4ge6tGErccnLK3FreFUAtXLU8InbzAl/PAHf/m7X7077R1dgVUxQUgXsG3qmhkkWTUyJAnfUd2hWsjQjZLuhh2v95mf+U4iyZ3CCpNdjZwpJakGqsaOMCHaWhI1TF/BHi2Zn3HkU05GhSTlo6lUi7kQgWCJRY+EKLyuBL+9U8KyrhEfPO6EpHIaNjYiIpEaUGuQqCP9g6tqURiH+5GLnfkKh7JtpACbgIUHqUeQgzAWeBB6LLSpBwneFtLXTcmUsglENp+A1YInULWN8mUZVLMrySCbIQFr5pt8
#WQF5yQC1oAXgDrSrvQPZCqegfFlDZ4Hv+xRBGpcVwYiOgjeiV2Uv9JiRgZWtkmJbw7rpOgusRKy5PGDWrENkpSnh6ua+IOukU8OLpy/OuzV8+PE/3L3/rYNEqlpKPYTetE6objDCmmCtbEIwfvBSutAH40LXe5O+gfFhfCSaLjQyNu2kGXSsTG1Cp6QNjTBzs153sYyvexNiTYchvhYvGxXaqV/aSB2CE8a06d/ekJ3aXxRYfauktBHZujeiCfOwGSvM0Ot2sEK1sdk0DNa3ug/WhY7nGZS1QEDm+CdYYApSsjreJxKTPK85RlCJCqhkgESdx3bxusQVlHR6DSIlY4kEIUUs
#kUMlhpwWqR3LspwVUFDAKAVn4TUiAFTQ+JiWQPDUZ5H+NxE8h9JRgQGKmiOcIrPkwDiUQqANWDddbxpx9GLY0XV2mLT8XnhkYZ0ONRqPN/LD+l7a6H4/BhSagPUv3+tnDeM4TB99GMfpapjcD+KtWE63Qp9qi5NC/Ayp1VRMN8ahS++kNlNXw7g0G1IZi9R/emOupX4DMbupRXw5zP/2ZugKYJmTwOqH/SheGLZhrvbLCKdhWEaMvwqXMlWWqhLp6lJ0lNX5YX2U7RumIgoRqNt0fdl1dL65vrl/sPYZ60vS1aW79d9k78KtId66jcm2XqffEGBFHYPrIraWNayZVn/9V5cj
#9x0QazGwzlhYn9yLflgJVykx8X+v38CLlW6trp+rjpqmyvHtM6/FSqhtWJvfEDf3q4DVdzqs6gdvwv7+OsLrkB4M+sEA6OxIeZZDfewTmh9/HisHZJ35lRbHoWiKE//2+nUeWNe0J+f2JnI+0DUB64epOMTWYmet0DphYa1LWMczwicvzu0l/CzuIfz2XnE34U/edYSZcDPWrA50JbCCMWF91DZt6N9G2Wm9/ff0Gr7jkH0ZOg8s4FopjSGfUYw15FCZheRXMnVqmF94Xuz7kOz9Rtc5YKW9zz8+iDmaiglZl5fjo4UVdRpXRzPCsxbW559+/6MFWB99/9MtvMy1AivJ6Avy
#b8erP8jed10FLMI7w6tlBkscZFC5dLkWF+pwsUD+QoxRMGhu2nC4naFErwlYzxOxnl+eGh7PDR/Fc7awFlydzKC6LrmfDeD38/6nr/SzLYLfrwFYofOL2v7tePXn2Xuvq6M1aA6kaRCUUiPkgPLKUc0hY1oWwJjKIctqTaFUsRFSGgNmkkKtWeWYpimxl9CYjYZzAIpVDahRtzC7xPUA6/nzyKp0Pk921o8PwXUJWncuR5ZZcBXPIwPrydUWVtLne23m1fUDK+lXDTjqsk1XASsHUwOntQcnGcYGBVyMknYcBNEaWsfyDBpNaWY58zljrMv4KCptGa8GxQcMORjFKO4F7ipw
#RPHc0dpm76vOWVgzq471w9XFfc4NnYB1Opr7wZL7vz9IuJqOLab7qncArOvQV7JNV1tYpoaCyZBrUwHuWwxVmwFzUHHjwZPkaOYR0EHKAQMTQ8UtoNgmNky4y6GxFYBDoHnpoWEsCDWg99XEOgesx8ea+bQuaiV4pbt3Dr3cZ50OLbMBq+9vPrD+ONt0Dlg88zXrSmAtr7qWpDUsZnBLpQeHZ+cxL2hLGC6sJH3FG8Au7UlKwIrPqZcTsKgWEjStXWx6G3OkXgewHj+Yj0cPFmfR9LnULzk63Dn8ifCkhbVMCDdg9TceWH+fbToHLMuryKChpKVqkEUjyXc1ahn3edOBxzDx
#CtWu7GhFqh6TXVVryLzCFPkcrIgNaCUceFmA7SpoWNVhRN9XXp23sB7syRQr6zGdj9Jx4O9+5xBXSUf7CB9sFtZeNx5Yv5VtOgcsQaB2QhXCNXklgTalFK6GXFkhQKbNktxpBMTaGpiTqiQcoGwsL2UGgkIGtdMVUEdBWgBOgFn7/vo2nANW1IN0Rh14iyZsTchaNG/NiceJJax4rMTa1rD2uunAotmmM8BaHfPnIltqc7m6/B8U68aBQ4d9N+HrPU8Ndg5YD9a0E7E6nw+frdhK0Fq4dedE8onTgRri+WID1s0Glso2nQHWtfraV169v5x6Y2CtkIpa16sePHu4mlrLBHFZ
#w1pDyxz7ua/IerFlfn7nwPr5LxZ9cT+3/802fambn/Mq2/TGMd1XPUwm1oytxcx6NE8Q71zA1SkLa/2JcFvDOtC7AtZnn/5or5/89Isi6/eyTV8isLbthG+8hvU0QWuxs5ISs+L5bLayErmSH9Zpt4ZLfqMvXrP5ud+A9aUC62ef/Ns3/2mve//xoy/mnfun2aYtvMyhfiOAFWG1Qmtdfp+LxKx1ReuihZWOlVbHa+7HwAobsK5fbXgdsD5/8s17F/TRZ3tidVH9Of1jtmkD1pHeObCim/vT56+gtTJrv6aVzKz4t19/v3M4ITy2sK7+lXDo227T9arthtcB6///c7+5PEXx
#ufev//OLPmkcx+Fs5uffOZqhQHYsgOzM3aMbp99YP08JlvPo5mVB1P5jA9aN1DlgJVzFv4Srp9O5mlkPlzKtaCUL6+yPhKcsrFWh23S9CsPrgPX5/6XM2kl3v/Pte//8SQJWaGVdN/3gcNtPzVPBYj2WPizG19fzDDSGNf4JYHeEgBxqcXwzA0nhsBlT8OpCV3DUDdIQP6ZqLI5VuAqK+GZx+FoODYaDFyAXSiHIgCpFYQPWTdRZC+tp3P/8S/bOJ8STo4rjA1+o2EIL0oc0mD6kcbFQCGiBlxoIJcm2QrsIFdyDfTRs78lOCEjoHDxEQ8LGThYkLEQED0vrQcg6S4GXoIdG
#dA42Rj004uF36fOcF/RVOT39+6V3dnf+Z6C+VVPVv+6amjl9eO91/d4jark2I2uz/jM117cWXyRcImvDwvI6Py2B9c67kz740dvvvWmB5XK6a83Tvq96m17UpR1dpR2NtvLzimbSD0Fq0/U0KRFfmi/QBdZPFO1/qBQ2s6uo+uAGMwnNbpt5PwtDUI/r+Q+yNctKsKhGYMK1VKYI6hAt399g2j4ecz2mqEymNUhnD6zA64Q6qoXlcEU/OzQQspxmbJE36EZ3QRbWklaHnRol/Xb0mnQhwCIL6y1rX939xrO3Z2Cl5BMKtaqGPlfNqlR6GHiV0Zi2Y20/DR1kKdEonTGIUocQ
#QscCguvcWTFCWDqEOi8LhDkt5RypRCJSnhWRBVasixRMlnlA6/OiorFMAV6qNgGDjBFLux/tjazIGsSanpdjETFaaDelZYEKoGJazKNi1HEjCun4lFgzSu+VYa10bv8PWsy5TuC+T1xp2cGKl9lZA8unRz65guBo6WV271tkEbOo0zBja2d+YTgXoXh0qgZvYV2slsC6fZdKa9/95tNvrAPL1SXskkFkRd3lNc/3Elmmaky7WtQyG/s0b0UG08ohgxZlDWMkN2iN7DSaWvaNBYcp1ajRVrJTskE1otBqlE2LSga9znoeaF4XaCrZVyi1MJHoVbEXg6GVkLRfJ+sWRStbA5mp
#PspWWVBpacK6yDgYDGf/zWBik2QrFQ2VGgUCpH2W97Fc5UFjZK9R59KwYsgjIO6jqBe1QhCAdzIPccbAgteJdURg7VAj0eTiWY5b1AlXy8xYh1lY1DfzubvmgbWmCwEWuYLfuv323eef/smHt9aANfS28nO6krIfV6bk0tYlNLaQquSFTFbfQdalgBFQNSJZdhYwaYtGQTZxx+ztgC6BQicGSE1ooqpN6jgviRmoRFYCWY1Y1o1dkFXBWGSDrOR+8dRaQLr9mElNBG7AeDamUYtk1Nkoy9qiBjrnbZHWMFHcIuhilAUCVDlQapgQrYSqk70830t16VzCPdPRE2GBlQ7irF3C
#wAPrFMSCowBrl5pDFpHKDc5BnAJas5HlQvFbh5dQne2riVkeWOu6GGD9/K1nvvYR8eqDt95dA9Y4PpCqT/uxSMoqrZSt/LxHwOKdyKqyaRgjPFVoUqgqNirv6NIBS0DWNFtWBfQM0Ln9GHeoikyVFbR21QVFXoCep0aWNW8tsKJBKhE2HC6GZXcSbj9meMvc3oXo09iA97QwguoUAvCq5GWVwUQJAauN4IBVS0AXzISg/VTFe6EEitwBq4torEoX04qrNoQH1mdeLDiihUXMcjGsiVykJbSctha4mnm1iGHd88Da1AW4hLduf/Ds08+8QbxaA1bcNCrpTdrVXaZyuRJiL1ZG
#qjHpNO+a9osMacx71locCMP0ALrkxjlyLfosNjUY4pVIVgWGLKpLqAc8elA4YA2oZLLiScfzBpVhg4q7Gp0KBXQbZw9iBCjrqKH9mki3MEVUd8GQpntpOKRhJ0Me8LBw8ffOoBxjdFFET8w+sGSfpH2KXqIVrkS0iARKB6ykD2hBTCTmMk7jPj1jYDF4nS+wdolWU7u/65jl+hTUorYA1iK5DPVlCGvXW1gLnf9bwlu3f/ri6x8Srw6AtTKC87wfTTbkXHWdFLkes5xn/ZCZVc7FC2AQbcOhE/AcZZMX9jLR0ClSjaStHE1oUZkrJHWjGeI6RMUhJaISGYcgKCKsGq3B2yrP
#aFlbBKxo8yIGQ1TX9KQu6zqmJ3WmIY0uE+gmTJq2gG7LyBV6ziEqsCKiJ7EOoZS9q5pGAMpEeQKuwZtWQ0n7JCoDRlNcta2Mm1bhTF1CfOHbz8HrXIG1zypiFA2WWZN9dXDWwdlaM7BmXM0e4dLA8i7hxWh5DuvWu7+m0tozsEi0bm9Fk71YrewwjCR7hy4qsLXcKGsZUaYbIVAV06L5bAJj87rptzbH9cQp7pbFzsY2y1qsi9qq7FMVWjdytsylWadNzhZYX/no9aewLuZGb3edLbDm5rpzEp0mU8u1TZdwwtVMrB3qa8i654F1ASJgzfr7r1zdRzKvSASve/9ZfDWnt91d
#THPPHiOUrWkCnAIHUAtchmMBhwPrubs//hy8ztcl3Nm1biHN69Ryg9P99YDW1sNLEi4sLDKvdj2wNnQBwBp+/877763pL0+Sr+HL7DFCkCQM7DQUXgZcPRGwohBgMYSiCYmE19kBy1FqaWiRcbWBLNeWQfffLVM1HATd73lgzboIYH3ym/d/9ua+3vnFH54kW8P32ON1Op7W5Umn8lhgMdQ5EBpIV1JCVt4pPEuX0Ilm1zebi2TtzMjamh3ChYW1HnHfvbdz58aL2x5Ysy4AWKQ//3HSx397Evvql8zrWMDKHLBYACSJBVbC/YmHRyhiNATh8Swsh6kFseYI/KyHxbBc26w/
#ce/Ojevb21euXFl+NWfoO69T1TCOj8046vRE2bB8zstjAkuzKDHIKuiu7CvkdVV7Yh0ulQOsTI8LrFmErJlgcyxrZ//nYRaW05we2ZpWV0jb29tXFxZW79PLnLKW6WVOIsW8jgWsamzbbkBWBn0IXbGViHvlHcPDlecoJU4ArD/NlNp4Y0hmFo2T5qD7nLzv4CUhyfqBE62uXrvmE/idg7rh1IBVMa8TuYRZkTSALOOxrMsUXocrawXYcYC11CIOP2trM+LuYu6TXrtx3dJqgtW1l176gU+RfKBLUTWHeZ0QWGWwilFXbIjgT8E/Uiym4aTAmgg1X1Jzw6aFNfFqMq/uWMvq
#6xOsrjpYkV72RSguFbC+yryO6xJmQNBAlcj7ui6Q9W3lY1hnc6zhX4+1sGZobVlarZtYDlbXt6+sw8rR6mWSB9alAtb3mdexgDWd4Q/cFIZ2DCJvYJ0JsIhXG8zaOOawOEq69amY+yuTG7jmB/6fVh5YpEsFrJZ5+ZPum/osAmt3gax9TE3dDXZcf0tIunH92tVNWK3T6ubNV2/e9MC6RMD6EvM6+ncJX3sKXudrYbk2I+uvi/eGU6NOwLKwovj61e3ZD5xMq5lWxCsilgfWRQPr38Mnk/45PPog1gvM68jA+vzzz8LrvGNY1KiT/uH6fOp9ia2tV16zsJpZ9d0JVlYHsHrV
#NW9hzbogYH38P/bOKNRy47zjFz4YMoSBgAIdQvRQUahooQ8RlIKgqQJGKRGlWAmBWIEtbraKU4jwSxqUh0DZbK7x3VkvmIWwxesQzNh+cWLIUMM2pASR2n6wkm6M0V6WjaDo+TxfcL9vjubqHJ/sPXu9N7tnWf1n9OnTaEbSy/nxzWjO6NUXL496+Y33TiLWv7FZ83pYH9UOAgtxNaabjlqT/tttLu39wwirKbJyodWIK+TVs5i/aak1A+uhAuvwl89dvnQw6vLBS//b3V2Pxt+Q/wiaVxw9QTsNrJV+4TsrqJoiLBp0n1i1AitkldOz37CsGtN2YLVdj8LdrLMH1gc/uXww
#6fKlt253Vv3Qdx9RxD6eYPLu8p1V2Ky8Wcs5m4UnlpBOX2cG1o7ptMCaaEVhFmUy70zIsriyzt5xYEX9wE1c2f7gN4hV9wisYWi0boahm3XmwLr13gvHwNrfP7j8wzeXwGq1Uv06soo/BKHtoGE899zJTG6iCcIQUgFjEWQ+upuCqFxehScCjgv9DNZrsUDCVrTk6WmJNX81Z6t26qs574+8sjsUmpuY1juF1mLGLuEYWSGrJlh9y8IK0zeXlrJl1mtbgNUPRcBRQTH03awzB9YPHa8uXrs2LZGsRRSEbd/1fdsPeNx1/7W6cqfI0OIxWZsh9Wm/9G1e1vYy4JU3FrDSXzmV
#UTHtc2gk2OJMQBmsLww6VpZtLIB80YzN6CAo3U3HupUyMbnrj0Hb9KS58m2ZPQhiGItRU1XXbMWi+ZjAYnNX+r7FOTtlhGVxtd4tfIcyaYqwKCOwViIrxBVuhCviFYFq4hU6WyOsvvF9KY2RUgZtv/ILbOcu4pkAiz6kuo+8uvDKk3+1+tWcfgiKrlFm0HXXmq4LJHihB9zzQg5xG3DGsMAHJnEvvCYTIPAQfV+CHzBmV09JsCKnyIcKGAchJHqAp/wu5ljMCVjGwxIPwi7inIMt5YLug22WV00bz/qB1BJLJEg8KTm3p+31gABmIK1YQq4nAg8CHxgPAjryfaoPnsdNTncY
#H6qo8dnxDBOeL+1lhPA9WN6VeTw4toBt5i8/PywxdipgWbkIi4wLsSZqTXOy9lxkdd5S6jwmRysyLsZy6WRg9Y0XNV49DLXXRN4xsYYFag64zghYV67uH1z48dc/8eTVFWANi7As/FCVYRxrv8mqVOpKS78vjRb1opbAeFU1MRgBZR4vmlA2tSnt0ill3RaQqFrxelFJI7lWmiIn7cWtXVhF6ThbGBkrpWyEJQJVGa9YaFlHUGNtFnSlUTaKauomZ/qo5Az8plad8LCuX+YQ6FBD2KgaUlVXDEVNPakBvcpUTVl3KeS1LqFoyj4D40NeBosuShQ28rRSsRmyuAbeyKhVUaQr
#BQk6wFhZmQy0qroMlKraHAqlQ7hnYM06W50WWO+O+SZZi6p1veOQhWZvSSsbXLnuIGXCkzWTsx1YQxh9mAeLYVgExYdRNHRWfZUkcaqG7uPqsLt1+xDNre7x0EnAOrjy/WeuXbj+9U9+9ZWLDli98pIwHLJw0UikQxUjVLgqRFXJQUATCm07SJznGpYf1lIhqBRY62cKkh7RgmdlF0gN3IiiBMaZBVYDXsd1hq21BM793ktthMWFSWivg0QBVLnfc2gt5BIQrQyIQnQHv2dVJXLlN1DkUgN1Af0+lG0MHCJVNEFYAaGrgNxApIHzsGdFjeADjcCqoE6W9y1L4JCWsARW3AJv
#Y8/ESQPAUDxtwOD9WlA5yNZrCWMzsHZDW4HlAqz1tDm7gd4dErAcrAhUZB21nrVHE622AWuoWVH7UV2WdRjUBasto9pFAp7HoLS/vZZK0HHe5EwnpiKrwxu/fO/1n7zV/QxXMH8sdBKw9q9+51Nf+unTyKsLBxOwZFl3izRbKBlT5PGvUQVNXddxoAFU7BmKZ2RdaQ1GQFGAjkBLBnWUZRBXIA1LdTkEvmbciDoEBhZYSQmiEVJrnxkfMlUOMqUIK9RlnzAjQftFCpBUvgLQIWBrj4EKA4PtqYkwvNZ1nYEJlPQVXoxB2Fd1FWCFxgepTWgjrBjSAkIFhap6XmSIUK7xjhVR
#L8cyX4VLYCU1sEYmFfhdVdc+lnAGoqqVAR0Ab7w6BNAyMMqbI6wd0XZgOWQ5Um0EWNPY+x72BSnAOm8T5iWq3EacIocOyTkJWO0Qc18yT6I8Jn0eD60FVgpqUUMwdIvejgkPC7L2u1TWwf2yy4gnyFItV0S/0hd/d+PnN37wq1+/1D0eOrFLuH/t6U9/4U+eRF6tf/m5HdJ0YfzmqOtiwoCmICbQDB3RAOMUrqSG4iBtgaVyEJ2X5xSzSOO1EvpANsAbUVbABVhgVTRsjk0VNJJ3gvUWWJ6JKJxpbYRlAFTqawATUpsUvM4jYKGfQbRgVUY3T5sSAg1NAtxvBXA8zdoQoF5w
#qlonkJUQ1n4LcuBFDuiYCOoaVMI6zgdZViAgrSBqQC7oweiJBbai5qmGGBvg/VrQCL6Wc6iLGVg7ou3AmpB1E41Lbg7p2uj7HuJqHLp6yvIKtynGcskyC82WLqGsFq3UBBwlu0Ul+24Elj5qIVyYXOuyHUyRV12vc9N3Zdn1Km+HOs913/dlXvV9W9SmGIs61O038WNWt2//6K3bL//qdvc46CRg4fvB6//yWYqvEFg/OAZW27VDlg09fR/5n6BoAIJGa99XDFQM2nhUoJSCtKuaDLIh9Iw2KeTLCEuzsqkQIEZLLbnCloANvbi0XUSjIyg7H6t0BCwj0rZqE6haWUVQGV0h
#agDsuJdvlEkgVISRoFWVEXgfbO4tIggUBEbXkNmFWhiyRxl85hT4GGEFNVOmbnmegTQQ95UpCWW1qVqfa62l7Aum8CnowSBptWKpBZY0SmnQWjUIOV1bq4IZWDuie+8SrtJq8//Q1uxRdIXMWo2xaLOg2kwnAquVqm883bdtr7ymr2XngFXqiNcUZQnWloxxCDoF6cJwbhah6BLwWLJofPAg6g34EpoUiyhCQ738a+wKvvHqB7d//uZjDyya1nDxyvVrF9c+pNo2ZKnm0Oj/BMaJB9z3gH6MggOX9qWdxEPqnXMAKbDQo5o2msJqUpAv0QVGZxh6nJMVPh1KTlWwiGpIjy/f
#+3H0JTB7H4YC7gs49rECWW8sEcvT4PnjG0Xfs0+yfEYsE9REMHLpSSU6eIbuSxYrCwnuKag5B3LIldhWBZ4AqEPPw+a+gHkMa0d0iggLNQVZN6c/GE6z3/csqiZaTWli1rM22/TaFmAtOmlo0F3LbqFGYA0pMICwGRRjmVIsMF2OtPL8BbKr6nnSQHzUmyHizYcVVA2HVCkIjwbTkT740Xvd4VsvYqh149XHYxDr7sD6zYs0cXT/4v4B6tLl5xzB+86p7wM3KQrQ2jwdw2SnzWU0zpKZygHGo8k4F+10FjUdsvWruc21IK03nx7DuZPvWrqjsQDcpejYhngcdDRWngfdd0X3
#DKyNcfeVIMsxa4/CKxdhrSUXaOEeM3nbIqzez1TlFXVV1blXqTQ47hIWumCyUxAtFjnUi6735CKBLo781EDVS5aoRSNEHIWQthAshtaHWA0OWLcOb7x1OAML9SpiyunS5Uu/ONxonLHHVBB5QFYC26JtwIJRj8hHFnde9w6siVoTrijSmmZl4aA7EstmTMgpFFpCFEKKdpZbFl+ErNdOHHTPqK8gpEfBvCchmwbdB+ST0pAOWEf1bS/lUEElqyQoWDOYmEHeMC+O4rhqIBravkk4pH3nuoS/+XXXzV3C7vDtFy7/8AejDg5e7zak2GMrsHY7ZrYAC9gnnT4xI+sMtB1Yv59g
#dfPdtaF3dFZfFY5vCd1LQoy0yI7mW7S3DoVW52nbFmEZUR9FyaJtF3F8VAszDbov+hC0hmRATqWLhYZo0fDQa0oRhEPTHQ0+b6VcfHjU9waB1bXd0SKAph8H3Q9//vwH3a2f/OJxBxaOYv3sVafXb3zQbchjs+4PWJ9/+nvfX+p7T39hRtYDANaG1mZivb8+7E5dQhdfEZ5obz1Kk0MBFu1OHsMaMtHVklxPtSIfWjcPK4wkxIOCBItCCBMudN9HEA6GQ7FQXpqyYCjASyJhGizutZekPBh/oy/+9tYHv+0Of/XYT2tA3TpcUbehv2Wz7gtY8MWrFy5dGXXh6pMzsP74wPo9
#pnVakbXJ9QengXcE1picoY1QRaLeoOsk2j7ilv8SDgmv/fzoKA8qngwOY7nv+0HR9dpHhvVd5svY9O1QymLo4sD0TSz9tO37KpBB3jdBOnRtImVCAZadOHrjEHfzxNHtKtms+wIWfOa7Fw6cnj+48P0/BUZaf7MAU/1Rx8cnracDzpxWsOXUjlN1e4R1B5F1Z41ZN8m6FWdWtUeQctntHbRoGwez0OK2DVjdUHiCZSkTHsLIqR9IdLa3dVDk9GTJdSVjNXJdkdWhtfNfc7aqZbPuE1h/eeWi49U+rYnx12CLucC9x2RKhyI+ri6450vpC3cs4xWYhfZgkqDC2FupcQ+wAQbe
#+nVgxRUJWh7v9goTp4ywbro4Cz037I6WDI1hnTv31PlzT507TxbdpXC/rm+NaRuwuqEpIt+Pi3bo1tVO3nSwWTLtH981AD82sP6MzdquLV/NccDav3714OIrI7DSGjgo368ADzxD1pZnaWKG1kTLI4BIwzGGICmAA3pj9hRZ40+TRBIfZDpN7Vib7UGW/CCBwFjflaQCxhYAsuEMeOPBcbsdDLe2AmtMk94drUtIqynCOofIonzeJuwXrsdapG+43XZgtf1g1T+2uHl4wPpHNuu+gfVjBNbzdgGfJ75w7cKPJ2AxUAFwBp7vawAvEEDAygHqFLjv44EfQKjQxwYSN48ayoBx
#D8gXUlML7fuSjkEIYTKeNpIqCSziZAk5eDHg3Ass1grFA8wcxvUOwW8jzvzAXpt7hjMptOd7wHjg26V5+K4hawuwjnl1h/L63AZKY3bAQlRZXrlICxMZSk4TtLYBy024npe/egjA+g8260yAdeXK8xhbPfHJZ65eWImwBLHGQNjUuoFA1VoCA98HqDPIlS4hUyYMFJgMy00ESRVXkOi68owQi4AZZBcBq667GIyEIo8WTaoWFWSmNj5rKk2REnCldA2RXdmH8DTkflcazURd6whLioXxE61qiLVOhYGqwqZ1F0FRmxwqo+SjBqwlrzBvyDLLUcsBa9RTZBytniIzdQ0naM0f
#odhdYEk26wyAdeHKd7577cIrX/zUt69fPO4SJkfamIX0DZh4+UdrXlfjbPw6s6vi8CYGCFVZUHFWgQrjirWR10RVFA5JUC+v1CbIPEbAKkBF2ACCRkCqoQ9BZcChqABMHPSMt/5yhQp/kNAEmeJpQ9fQHnAue1kXAFIXNbAe8aiBs7gDVe4aru4xwnJp0s3p/4WYHbL2HK2cXOdwZNY6smZg7S6w/o7NOhNgXf/qp5756ZeIV24Ma4qwNDcCPM07pVQCjLSMsOpeBEaJ4KjhVCa1r5E1sq+UkmmRZ5jBntESuBFocwusSEFcAfONMBzKHDjUEUCehzUwY4FVQaABq5amVgU9
#u5GQqmoIhDK+6BcShBYgNStU3UEdP3rAmlhF251VXLm0GmF9+dzXMDlsOWQhq9BimoG1qt0FVsVmnU2X8OL1Jz7zxKefQV6tAYuBQmBBE0HSkmV8bFKnsgPZewzKMqhzDVRYmgyBxVsBHGRT87qRxxFWbKAJQdlVfiINAVbKFBgBVe4irChUwJoVYOkwL8ZbGo93gnUhQKKFThvB+hCyKmwg6B9JYL3/e2LWXcbe3YR3NyFrj2BFzPoyYgudUefd/jzlGVhOuwssNuuMgIWY+uJnvk282nxLqCHu6tpA1NplpElQpaB11YlSaxrDWnYVoyNJrMlaVQtoSiiasbbWCmmVdlWb
#QzZEvK0hb5SWzEVYQmldQrSMsBj4fe7bZRi50ToBYmEbVKbq/QyPhYHciEYpI4VRdftIAgs1MusObsdB1rvOTKEWag85hRmTzWTGIXhLrXEoawbWqJ0F1l+wWWc2rWH/2vWruFsBFh8XzfEYeD4Xy6VxxiZCAPeFYF7gAfcYk4yEdaie9LGl4PYCJPSpBKSkEryI8KkSH18cYiUslQDc3gwFniRHcCpnVj7HhoKL8XWjFPaaIOjBxA5OyTpVhEVpfRSLdlO3cM/yym02ObkxeDQzsJweOLD65l6IlbNZ9y4u7gqsP98nUu3jVx9JF69+bmOmO6wuwePOASXr2DxWtps1U/XR
#ReNOrFx942au5lTN1Vy9HyUU7OQsrO3AIlyNzCJzZ+NdoUukPeKUzS5hnkQzHVbHsl6bgfVggUXE2i7FZ51C4u4R1qe/c+Fg3wn/mvPZXSTAI6atwJpo5dL6xIaJWRZYkxyxyEzIcmmOsLoHDyxS322Tz2d9bAm2Ivg8rprvtH/liZlXDwZYllkjtDC7MGvClpvesLcGq6lPSNZqotW5OcLqHgawtuvv+ayzARZ1Cp982umrn2OzHgSwNom1qpvjPwvRTBHWhC27bY5jzWNYqN0E1r/zWWcGLAaoec3RBw6sCVcjsu5Mbwvd2g2U9tZpRWZKFlfWjmkG1i4CS/BZp9O8pvtS
#uwSsiVp3NlbImtJmhEV5YxSLzL1EWIfd747VPS6rwTxsYP0NnzUDa4d1z8B6n7a7/rXQRVhf+dpHZWmFxvFqirC2jGEdvv3GSy+8+ILVS6+/PRPrQQDrn/msGVi7rFOMYZGltDb2Po5f0c5GWF/BtI4rirM2Bt63R1i33n7h0qXnRl2+9MIasbatb7VZ60yqn/4K7ce6V9s+JGD9D581A2undaou4TSL9M5GgEUZI6wJWZvzG0a5hWe2AOvNS5cOLlmRc/mNEVg9alxv1Al9Z9fVD92pNPT3Wadf9Bu10QwrNZwdTrrHwtXuh365fzDACvisGVg7rW3A+j9Mk6ZBLMybn7En
#YFHCfNeBrHsew3p5Wg57/+DScy+PxUb/P3tn7HLJbQRww8KDLV7jF/AWUULURL3ARQQxWy0BdcJN2D9gu2wRSLFXBAKxz/CdjJuDEGwHghHpkhQi/4CqNHK7SWEGjHCpeuEys7vf7a1fPt7Zd/fxGd68fTrtaGY01/wY6dundT6NY+thXAV6B2u7F/Ddd6HVCK27CAboLdw96JsB9tYOIgz9c2X0szrEYOLdYVoDsFg760kxDHAfwNLlVa7AetjyEhXW1xuutmv+fPWtEuut99+/RdYZsVCoefk9rD99+GTl1Sef3zz58LNFGxkXTI2gLFD5gt+YVZ+xlV2KpNnKoGz5C1UW
#oBLVsHy3Ni1jYGKqhxTpftPeOqLlos/K5Dgr13nIBFsgTRKNX10X6yWpVqc1JXAFKsAXfZRxdYctGPUg5o5b16IK7Elwg/ZZNzlu6b4pYF0fcb8C68HLBWBRgUXXJhuvzheFbyGrVmadb2XtN7EuV1ifIrAe39DZ/b/9+e+ebsDyOQqV4piCDRCtAwSWd5BUlwDv0GbW4rgbxAjOxpGEzEc/QggAzuFUS5ucBSAjywY0pC5AjMGih7eBogXrIYZoI4xgQ90isBYDiINPPmJIvBLGcJWdA6DPsFhjUpT0iO6B8GpLATHpok8R8WMdDrg1h2j9nGQCVSctfERrnhPgsDdNXtP1
#doQ3Bay3y6tcn8N64HIRWHtibdtYX60b7/sKi3C1Egu/uxKLrj2y/nYRWE8f409GH/3o3acvVFgOkq9GgTQSOtWSm0kJxZpJdngnDAGCtLlnkoukJR9IBWQeuc+NzjVXlckNR6/cClknI0SvS+Fkn5QQYrSs5jL1NEGEIBXvgdeCeSDPNsU0sJpJ8DgANkDJv+IaPSk51aalGAfhjcSAg1DCgxSqQjJlxA1XkjlAR7TKToou8uhxKq+EDDV2opNSpY5L1rtTpcWpjiNYHkNMlKieNKP/JKar3lSF9cvyKq8ZWEUl1a3IB3fa8A9SLgHr620Ta4+s8xKLKqyVVtRstNqQtXvc
#/XKF9cFvnj5++vt3fvHFzQ5YY+BB+EZNMMaxY1nWU6iiGnru+8rDiNqWAxsmbKt+mt1yrXLy3OfaOAZZGM/iJJtQDZ71vEMjEbOwnUhZalfFxFxdTzD7jo3MGEeagafEZ2BVIzBfq6jlIEHwUTqKAZyKLLyEiVJ3MgNbgIXuz+omE7A6MTWmRmCB0jkC189anFOZlucUmJ0GlnXzrFeZloRHjvxiI6YUqjipZqR0u/QqwIK7pCuv8pqBVXBVbaLElVj3sSRcP+ePY9Fn/7LCt7b6am1WZs2w2q0JX6rC+uTH7/6dePXBHljJMRA2Sj5ALSXLakggnBoMU1IFGGMtBXe0HBQw
#cNQALewUGwJVWKatU9Kmr3NqtT0pKa3l0kfuk7BNm1KnrMSAwzxBBK8Ul8ADehqdUmNyTD0acKeElDrITjetTBRjZKGrMAfLpBR906WkuhlYibtsagIWx8A8KqqwhB/HJIZpnlOmGtkkUgQ+6mbq5kUvVVipxUSNHiQaNY7SHeBNnNbgyqu87tMajmr30hl12hOr2Pc3zR36y/Kq70ndBh/sG1UvA+vuCmu3JtwvCemzya7C2o7y+9dFYD16572fEa9eBJbPnuksBph63vFpqKjCctWohk5MtL+UWzH1LDI7GQYwqQY8Oc46l7kZWErcUOEimsBgGiNMdZ1YyMJStSONFQl4
#n6aOQcxN/UyLxEOuTS8ysDbdAqs2z7BfM9tXJo1TrTILlqU8Ah8mSFrl+HxJ6LJegJW7Iy1fIwdpMFsElqEKS6fsKrdUWA0CS+Zx2cPKAxWE2rOYZROrOL3SpnuId9n99HCV130eFhNFuUnB+YofFOwdX+BXWW3tThbNXk/Om+wHytNecxarOvdCWTr7+R/me0guLwlnZp1h6/8uCwlYG6/wuqvCetkl4Z8f/eS9Lx7f7IDFBTcAwrVcGM/nCosr1k6qT5LPu04OtTy1lZJiVEI4TUWREVJnXdXMZMkU11lh22TNhKJNpD4p5hW2XCgY5gqLJgBkDFNCEbAanQSvN2BZz4Xo
#cncCX1pQGAO4Tw0TdeqZFC5ytCZgtU3agAWR2UzAio4LGeSQxnnOnssmdUwi65ome6bi8lfCBtScbo1pNJNmUsVXOXEU7jD71eEqr/3EUb4DFt3OauGd607zu2nWCAVzxdrupKjiCY2OvirKTck20u2tT6wQ+xD8WDwfPXqaypPz3qt3dUHKbzn700OssS4B65xW25Jwz6x/r8D69Rmyziqs7a+EFx5rwCcaPidebcAavXMxjWOI0TqAaNEpjM4n1AA4RyYQSJu8wxFvQ1KO9rUctuB8DJB9UibnAI3O4G3Eb0ALF+cQFDUsE3igaN7hPWkCjqIadYsBjGix9Md5ItThtBab
#gCM4fGtNAyGsjpF80WV2D3i3zIkN+cVElhAcWXvnPCWN1jmAbpZ038ARyX84XOXegNW4E+9jeSiXsz5JmFvbWUVG61ViU5QILJLD4mDFZrZqF+DUPTJn06B4Vjyf5OhLCnVc729jFL0u4+mEZCPnLeJzYG0T03fXXCba/VdY39xuYt2BrbMK63xJuJ2N9V023f/6hEi1Hi/75OYvqxoAxoj/UG953JM+QBpSLTZpHQfsQnSr49JAaLqGhdi0mnmIkMhoHttCLOFIu/rMmvVLss6XNmNIWw7r3W2AzZ26e/dFufeDzRplTYDSdUu6bwBYbx+ucn/AorfmuIaZQjlXVYPvCuY1
#ta44dr6dq55DOVRFV7XloXUdAqv1XV8V2g2neooSnWQxs8/VBe9MaDBkNeZWOBN0gfqhQk07BS6cb4pqCOrgC9WXzmAI8pOFbm1VlIU2Yii6GnuC5neWURb9wZdioLpOY7/sXH8w7VA0NMwtztqY3vNLxLp/YC1rwhVX9F1hRc32aor9knBh1nrtfwK94epShfXff9x8/OTjRbBz88/v/+tnGPfSNToAtR7GH4pA/33SfVlgqcNV7hVYZWGMsCWw6ljx0qtyqo9On3zRm8NgEDWesUlVrvRFa491Pmh3VNOxtofGFr7Gq2RoVYeKjZxnLoD4ZOyBZ8ngpGzZOEJYkAdWVeNx
#0GV1dGJkBZiys4U4qlhYV5WUDuS6GMQCLNuVTSiG/iRKJyIpZcCpelQcYl8qV9aYlKjiqY1H7R8isBBX36zIOv9h4dLZgLUvsTZanR8yc/G3hF9+dvPRH1f56ObTL//zP/bOGMRy3IzjgT+IiMNw4A1rSJzCBKImV8SwhLhy5YS4CLhIY0hgG5NKxUEKNSnuAllIfKRJFUhxhaYLHKzK6wwp3RwczlZuzFzn+sHL+8ZytOa9iWeXmbdv9vwbP+EnWfKrfvNJlqXuvhjGsb9JH4+v3vLn3lFYFds4t7CqIqohtYBXyCH1DBCrQPNWq7YCR5llskhLGKYj6scpQX002SrdoBbI
#m4xaUilQUEMwAnzuEmpR0XUcjOkQYSnHIGky8HaM4BkfQcNEVfdMpWAMsWaByRWpS9TccEDH2gNgRkHlvlYBb24yItAPMPGg1BAWBTW0zvm7hCSrazuB1OFWmlkKi0x1HGG5MSyS1dpTQmusl1efW65ekq/ujba16WOCfu7DCOvfbOOswpKA34dCAWEbqwJ15jWU7WvWCMYnd8hA1hEJK4bf8jqB13mygMehBcBr0prMAZlFNRgJixoWNaCjqoRHrXATsFbwNgJXihlVgTcBhI5aP+yYTEhIZQGE+xQ3N2WHYm4iEwBMKwUwUloXUgZ0CFnCg2g491DmCBrO1jn/U8LruVdI
#x4kIi5S1FmHdfR6W49V//serbqN7KGH9iG2cVVh9XrY5kpqXqYmlTIeU76q8CwODwqRlSPLoFWQPbpB1mRx50mfV4EdtVqRQOswzWYIj6orS8LgGa0hY8RBPEVbY5QXZCFqFpsjHMM0ryQzTkvV11iZBl1bjFGFRG3ldm9xjEDf3r6tDmhdcc1VTeZk1ft4cMkyIqM2LFFpmBaqChAV2xEVEWEej7m4Mi9I7j2G5CGtb0727EGH9mm2cVVhBXuQBEAiWlQJenoqQx3EZwY8ZkjLldFEcIYrBY4a4iGIPooh0iIhq+kUkypQdQFjkPoIY06RUpKlPFYLpOrpVEQRlHHuizBhL
#wDNfiCIGRCliJgJMbRQR4pwDfgzERUJ3LxPEnGUB4OdFiCnDA0Jq2MsKgSiCl7AVzi+siWs6yFeUWF0t+oVvPIa17UvYdZchrH+wjTMKy00ctdulzgml9hthv9oi0kNuQOdwDcx1j/dJdRdMp3Ctu9vZS9y5uz9sS/P5nGEbnmtc4rQGwsZXlCwjrOXSDW4elnOWm9Ww0NUWYRHvWlgt8T228UDCCmJwB0SIt70FIq1VgPkrHWssL+WLrNX6x+WXsmv9urCoT+isZQ+HWzPZRVin5mG5Bfy2CMvyzoU1jOOYXuJ05kfFkbAcSQSGmTBhb8+2PM1dheVk5ZRlORlh2RjLJotO
#oQuwtjGsFc4jrCpJfllFuJR/no+U24UFHiev4W3KOYewHHbSOyUn39NZvJpzaslRm5KttgiLeKfC6hM/iWW9i0+/ZgFMn3W+5f/7TwjL4Qcz/oUuf/DIeJNB98PJyeX8Fl1CZywXX20R1irnF1av/X7/E4Zkp4gqBJsB4fvgMWU6TvdMEAm2DhhwqUuWPKCwtgVHHWcR1jekKjLVTeL+Ti2YfLS8DH2Ox7DouFOE9cqxzcO6d2ENtZfmVVU1bSWlrNROgBFQ4zjuJMYBwV6BOSCpxGY50OxWp+Pgux/iwyeMPWHvH9ua7qucUViWa/t+zrULsY6nNiy7hHQsYqw3fUr49Zdf
#/MvyxZdfdxv3LSz+s/pAxnGAoaqtsJq9UnUOKY+EpacStgRm5GArPP/xsz9++vyD3zx7/wKNTVirnDPCuj4EWfZB4TzuftvA+ySs0x3C1wew7hZhfXX11xef/OmGT158dvVVt3G/wlLB90EwTiDTs7BGTrnAJCwQjIDe2RJmP4SNsEDYvOWXA3j2HB89ffL3nz79+IP3zlibsBwXIKzD32IY6/pozN11Cu2a7pQuQqxT00ZXV2t4+eL11RpevFz2Cvuj8/71rNadrm6MdVS7nVOX5zhqtp0zLvNV6v8jrN9yxg8wgiN3wrrRkVIgYSGQbR2BOWEFpmJI20A0omxViElYmWlk
#AGQm0rmtA1mJRoBqPn8Ghqef/hC//2gT1sbDdgmtshav6BxJa/mU0OpqaStKXHj1u7Uu4dVnf5mhNZI/t9kD0XWm7Wb66dy42vMef1Np3Tlus0rfNO583km6Nd1tTFtz2R80XW8u85HB7cIqe8Yww+CEta9KGWKYxrCCcSjbfQQq0VQioPaC7xrk+8HU+8EHCaveG7UbQ8h9uy/9XV92+xDdbtgnoBGsP/wA7MnHPwd+8atNWBsPJ6xDgPXNKWWdflL4ncU8d+J4FpZ9l/Bu+xJO/Pmff3MrjiaRiOXQRWpopwzaSHVoaSNVm0P6Ebrv64ysVYeZa7PX5qSxaOX20dbu60j3
#N03okOInx3/ZO58Qu5H8jht+oKyYCCZoYBVn5ODKwUUgcxhBCNHB1BKoCSkwbEEmhzJZ2ByK8WHq5gzaw0DSNDZuy+mLYTGkYxZTYS/JJYIcMocsYo7R3haNyaFII7yXRecHL1X607L8Xvv1zrTbz/b76nW5ulT1e91gffhVvV//fpNc3RxW5s5+gbpip1VDRLuN6R9OBxYyPqS57iTDCVjFcrGwnDGmA1a2DCFcqh5Y7g6FoNVyGQFdSrANtcCCZMkBkJ0ml5nnZYvArpFQuclu4Qe3vw/ww5vgw/VPd8Da6RUC69ezTaH9slqJeF/xsNb7WJOHNcVhbQbWvYOHN744nHK6
#y0KGoqm6as11Y1sLrLbpC6n2zk7VCJ81jULGkYgt3Ky6a9pUtn12UjvVftmmGdZ0BptuqwS0qRoOFoPdKnfDTes6pp/WEr4Uaesq28Q6L+y0BRGNccZ6s1ujU4H1J8hA3EphJXmZP78lDN0+0fQeVr1sF+2y6IG1CP3A9yBdLqljFQaIl9IBSyxjO6OpQLpOvyYH0w6VWt6//fsAV66ABz/44bsFrF1Yw0V7WO5yr5FZ047weCW0YfCwxmui1WoBijNWft63/tXjjy7vPTgBFiq6QjJUVwTxhmGctSlNUdYmspX2O0cfgyUuG4VNZbIw5IYgUtUEJ6UMIiVkq4nhFBc5xrLN
#EpwbizhZE4aIo51CqDAljlVFTU1xWjGaGIGxaEqCWKMTO5QFEY1D4vCGF4vGSESwaCVKibWIsdoeYp0GrL8BZCCtwMlzHTY/dD8BVotxgmJ4/tCdLZd8ABZa8h5YyM5oC3Cul2dalLg1pvEGfX4V4KNPrImb19+6B/clwILf+fDaqCvfe+t+8w16PcByxHr262eOVWNeLPu1vorOvPLzqos1BWGdEViPHu3fefLx5fsPXyikGpdYU1LrOqsEWiS4lJFJlUaFiisHkWSZioXCzpdK04ZQk1KT1TRtMG8Ib/O4SVGhUa5jHWdFYaqWUhPysiuJI1NGF4ymskAtScqsjkklY21n
#0rTOK8QrmjQJMSwpu2imNHG1U3UoiygvIl51ZrfmBP4UYBVeD6woz/NM0xeA5Xp1vyWUywQARQOw4jAKIV4KscRAl7nn5UtkFwBe5j6wJeuABWpYUxuvF3xyA+D6TQ/e++LyW/fYng4s+P7NnxyN+vLHH751v/pGXTywrOYulkPWSqaZ/nKFVFdqP69N3ndWYF399PHjP7185+H+c8DKjSnjCussZlWjCI7bRLUN0mkmohRHhXGlAgXGrcL9lrCNcRKnjSAoWaRy4YCFGgs0GaZJmDOkGjuNsRqVrsCWBRYuUYWKRBXY+XPGoHyRirblVMfUZLg1VWwIWwrSbQkjJSrG2pZI
#O9AykVmzUbY1LtYpwIo9iNsAlx4XgkuUlKDGOKxqEbieaTtghdWybZd4OMOyakKzCIK2Abqs28VS9J8S8uWiXWZeB6xhDZo8LHj/iyudb/ZXN96+h/YlHtaPH+7tj9o7/OztC+lY0esH1jNHrGdjwPvp2fzc65RCqj/6lh7WnUc33vv8+uW9w+crP6PSsiFpcdYammRxlcWthU8dlxZYSV81q0KUsajMHLAaSlukTNmwpOHYsm2Z8mUed8BC7uSqLRBvemAVLXHAUrilmLRYFbi2rGoMzlvCFpZmC0Oxjs2iiBs7wMmi6ry5xYKRhZ0v04UlW4a2KvnyemBRRxHVFAslO5Wt
#btEArJR6ToSAzxIAP+Ushu5OwqxIzDEAFgFZJont9gsgZl0fs8C2PnFrgBBvEFy56kx87+O38Jk9FVhw5Sd7B6PuHeztXYPhxphdalXQ350N9EPwwtDq0jWDc0srVr3fQltSC3qzh3XcXdOx+7QptNc8rsF6WNM14apD1sSrs3tY+08+ff/qlw9nlZ8jwjEuG5QrRtMslmnUprFIUsuiKmZcmKrlyaJZEJp3h+6ELDgSVAskMV4QpFUkkqhJRFshwlnJBBaN2xLW8QAsidrcz1skLZd4zGmF8kbHjKFSMoabFAvEFylbqEi6LWHIqCwiygNZ2zYUxpmtt0ZrgZV5nVIpVC8p
#+JhtacrrNnSnhwVG2a4HdJnY1pvNmhafLJ+Mbsl/+Q06R2B9dLR/gqvDg/3HQ5g/IM5jT/nrbCVexO1dGAcCFQJEnFFBwO/fDQQCH3AIL671fB3NByHHYIeH+9NMoCn4kDLYlPbK99ff3DD6GoF1PG0KbTPFu689eL+09jNCC6v+Nf+U8NYZCqnuP/p8z/FqAlYtGVPG1KrMKS8bxTJlsoyL2mS6KRjTpjYqN1WtVaFMbYdzYxQVlRFuasmyYY02puQsM5J20/K8VpWbXBu3LquMKipVNxmVtSrtIGNFkzNemlrYFZ1ZIeraGaGy0VRlurXWCW+d2a05wloPrN/1OsFMv93/
#RR/oMt1lpnk5sB7vD7w6PLx9f+9JDyxIKy5TKPwXc3vaTlgArZlAJ8lI/cIBi6mGk2HEA42HaqrPZyuFSIGXBvMip5CEU1eAd2JCUNtQObz12Iz9yaiKYUoviuTwlqekSvUuQGfcErpd4eBgre4KJ2RdGoJGXTPbDn4bD+tf7rkQrMMD+48F1t2xkGrTtk1fQLVtjf2ui0xwQ42p7NBU3rQZAkdN7WZ1jW3bpurXOEo5U007TmtcO8Swd/a61k2pu7m9/dFa16mtWmfFuMCKMqt1pI0d2ZoTrPXA+jPvHAQ4i99Gh2mm7w4s90H3vfuPrlw/2hs8LMgYeOBrLJIuYzqCNAKM
#3AuCDKhw9MGpiACwSHXYsUKDT938RKaOVSyQqBsXLASEiZ0sGx7iAGLOI4hxyrt1OAiTRMQOhXlNIBHUh1gwsC8aEelu+USkECYpgY5qpH8jP0G2TVsVQyptJwacKEN9D6Ik5b5bCEjQYV6UAKQXUtl+M7Ccjsdr0hTeMPOwJlqt5EeekDU4WLdeHof1bw/uO2Id9Hrw8ymt70nPNUN3Glr/1I73pjXT8Es1vdvUzKuF9YPuShFWzZbVD1sDrL/1zkW70KIzAOveo6N79w6Orl49PDjxsHDDffCMYg3yS8HqWHKoMshTezsAWiTEwy1VFaQVVU3QgaQAxNMKJQVhkCOZQV+p
#oqKyBNZQUQXc0LCMUMVE5aUtzQq3TqO4ZbL2HQrLNOBpzoOKcE8QYs03lJswFmmZRK1KwANeUO7nGSkpNIo2CDcyJFmiMdF+hWRNrEn3oxnBaw/lieJeI1kTJV1lxC0B1vG4J5zD6nhNocJL80wNHapW07mPuvXyvyX8+uDBg4Nervf1G5BhpjHbFDJqtRZY/+V9S21rmu+Nen3A2nt088bR/tEfXT06vLc/AMuDOK9jqCJQlCoAJlEW5a6KKribtJFZgDV4VZQnEJa9p1QAxGlJkyoGyErZG3KMgzxxRrI01OAXgSK2T5IcAmvfTkCoACgQ+JAq8MJE5aFJPeBlFgDNABSD
#OCl4WPvgQVCGAIkGwIVfRqA46BgqRXQGsiKQZB07tbUd2juyILJyP19G0TYBq2eWy9nQbwttM0Frdoo197Acr2bMmraDg4e1oZDqL3724O6gf/rZV9/UO50PsP7Q2+nCgPXws/c++fdrV4/sycYELA9I4RUBSMo4AMm8TBAuJThjwCR4kCjwiziPIShGYPE80RywVpA1YjCkMYBKqbAtiTpgZQmApImEsOyAFaNsABZVkBREaIhU4bM284AKN5doazfSzlxUeABpBhAXgQ5Bcihir2KEIGDLGNIeWBmE2gcdK5VSFOoAFMXbBKxn7msW8d5nbFi3JbSoWneCNWlGrA35sJ7+
#6n9O9Ks3wL/aTq0A6y+9nS5uS7h/9NnlD689un/v4ARYwEkocygCUCw2KCoIuEqpi6S/y/IIeUkGfhXJLGBt0AGrBE2h5GGEaj/HWg6WdIgrn5oImzCqY78MaRGhKiQSws7D0gjp0cMqgWcgtY/8CnEiCiBtjEyUMShFVHb2tAhxVKdBJqAMQQkoKNg+CrC2y3EZOmDlEBY+FDHVfhQHpfs1wiZOWrQlwOodrJ5ZUzTW2mCsS6vp3IdrotXmLeGkb0bt3KtzA9Y/eDtdILAOLLF+cHhoeXUS1gCJ1ir0pA+UQKo1BUgURHk43C3zIo05+DLylWYiHD6gQ4WSKSryBETs5YM7
#w7XtsVzpBEDoUETAtJ2RUAikXQgispZAxrbrZzLIcs7DXDOgKagUS1mkgLSSJJSeFYRKC0C55p4vg+7HK7Gf6SwUCcgEVNbFZFjb1nIMvMixL31gBFjBVbw1wBpP3Z/ZZtCzeWDDGIc1C3L/0bozLHuNO8JdTvfXAazf83Y6R22Ow7r38In7pHvysGaRADArhTrdhnkM6UmownTPqf+WCxisjUtGe8PUmQ1vbn60O9mb/3jj2DDQNbPlk+FJrxlYz1wzRWI5VK2NxRqBNa+XsxqDNRJrB6yLB1bq7XRhwLr6pYt0d4ENTvt3XknyQh+4eIfi4c4CrNWPCtdEuw9hDbOAUfta
#8bB2wJp08cD6O2+niwPWe58d7O+N2r9z+wPwXoEgeJcKHm4C1qjj2bZwXkfnRJccrlZPsKZs7lOUu71u7eoSXjSw/tvb6fy0OVvDlc/3Hj8ZdOf2tVfBlXetLuQmYM2JNdOUGGvmYc1otRI0utsSTrp4YP2xt9M5anM+rPc/uv7nva5//MG7xJXXDazjvp1zazrGmjys1coTq7i61eFq52FdOLD+epfA92KB5QHsUo6+Pg9rpNUMWe46HoE1w9Wqh/XcXz6fxcP65un/Dnq6i2s4B2DpXcbx76pdTveXaXuAdTwFj46HWFPt+ine/dILuJqfts9ptdnDevrLr38x6Otf7gJH
#vzuw/mD3OO2A9abr7Ifuw5/nzOt+jVevS6dGjI4e1rgjdNcmD+s/f3r/Hwcd/PQ/6p2+I7D+Yvc47YD1xmszsObMcu36o3cHrAlWL/Ww7Gujh/X0q7sPntPdr56OD2B1/g/1VuVXeEXA+vvd47QD1puvTcD6zQxXUy6/FQ/reALWSK1ZJveeWQOuzuJh/fzBc+llDx78qxsb82FtUtNNMS7t1Usmmclk23XM2imbtX6umQ+sfjf/fqPmc5rZ0GZg/d/6x+mUs+Ap4BpgPjLqLU0fugPWlmuzh/Wb1YP30z2scTM44mpdKveOVpvPsP757lhIdf/w/izjaN7UY26rKQ+W7VZD
#rzYyM7bNZUt4U51kvZo3RsSZ6WYrxlhlu8X/s3f+rpfs1gE3CC4ZnKmm8GBQo0pN0ghCQK+Zwk+NcCAKpIgeJIQHgm1EUhkVqR7mmYBs168wr3jIf4Gwwa161VOqES5VX1gfzXzHc7/s3b27/rXFd8WM7kjn6BzdZe+HMzP6Hi25S86UWcV0lXP4rcPz3Fznyk3Nx7y6pCpR86lfllAO11BuW3208Hv78J6Pz6Nv3SzsxuCMNK7bjN8XWP9wd9e8SSh+uV+4UmIMwyLQoUyVUjcWkMHobrKZ4eWsu/4ErAflo0RYd5a7d2a9uW/994BP9+4Iz1vCk1dQvefOz19/85OvbnO6
#y8m2AtpPyUBLXUuDz9rbbUn9Ek8dNzNpzpe1tVK6DM7bzKEFx8Y3A4RJmdd6jSTveUl73Q2sOJTaPW36UIOggKBbqXFp/XN3zFOzoLuJC5jYeOlKfTJUeKvEX/t12y3srdKOAdTCoN176VZaO/OePlm9Ut879iOb6sU1kLXV9wKWvvvSnRQjQzgz6qIzjBpWq8TAkTLo8iT1Qaqxq+xKKJyZfM8LqDRDLym736eNVO+UjxphnbQ67gjvBVhnhAXnGWKdtHr1n6+OG0I4voQI6yGwfgo3g1999y8/uNn5mcTXmiWrTTOLLTqXaKoXumTrhK166qFLYZOp1U68+lCzEiE45aoR
#+sjN3is1qU17LTS8vq7FCk1ztcLaXN1iOiPkKKO1ujmhUvVOq1WLCIJuJS2TzF7IVKxTalqij8k64UvxwljQKiGsfU6dT2qSiRkJ/rPcLKzUKAUqvVW9UIXZpmI14L04J+OqhKvJ5GJDsna3ajuwkllXk4qJLrFZB+qEK+8BrN8Md4GVFgQcUogRzREapZoRJVIO0DvEGaELRUpDv57RU7q4YRnQMjOiRAfWkZBXMMQN3S8QXT1FRMnphfxE3wUsNIxHGV7IP8dWPm6EBedRTmgduDrjrA4sgNQZYd195P7qvCV8HGF9+8v//+q7f/27L775+nZfQir9uHjNLXVMX6WI1HJR
#Zq4n52axAUuw0qsrV5Us0ppRBEk1XQpRMnqsBEl6VHoWG7CEtVURzeaqseZTscwyVXMBpoWZW4P1QgBwmmLJaenUVDLIWSVlFtYYBkNLYiaNUszJz0oMvuYmRe1zshWABbqU6llXrjTNPaqjmvKmlSTVYCUy8wurkoCLtmAZKdfYRJIb13GUEqxisAqTzThGZDMJJC6gMS9qCuUxsPDdddg4D5cBsXCpdskCOSkCsusSe7alIUlOh3yRGlm1hLGTzTCOvKDxkn1XCnjOSuWRNYOFZZHQpglCJDtMs9DxhfyJ27uARflZ2Cdk/fWBBayC48w7evLqKGey5A1Yb6xwP+Or2yUN
#7wesn/7oJ7/81b9//4vvbjZSnTHh1ZJW8WKIsKzRKIhZcMbhtRBXut0SEsec445cF2PYtTbNrhnnBjpElcbMtZMMl0YzaBdKuMgkXAMuxF8TXikzjNa1JFLynK/UXRt1mr92uGWSOjVUbYG2kq2YK9XXSmPjNuECuou6gv+amxJ1m1PLZaW1EvtaL2ECuDkwTRzMKBWn5kjttVZOlrqSeA2kLeK1oe3qaKS5cRNPqx2Di7FU2WUlxfFrxOk11y0/ApYY7gKL5MsGrCFPiHlahKjYKEQjAmn2Tl7iRam5SlEYGpBP1lzGEGeUCJrTJcxaIWQk6A+rWZLeByLLt2DMiZfxA307
#sBCjw6lGPmXK+FsA6xZZvz8fvN9/6N5JBedW3/5FzrkE68TVl4+B9c0//vDbL77/xbdf3W6k6nKtltWMldYhUcOvnBvtEo1NiEpi6cDylnPnKABLi+va1NICqaWQuAocmatNyBWnlaTSgeVfdxC1SFYaayKZCKM9CCJOkZaVhNqY1aKB20hhSMmCRE9rJErhyiyMCY1b0C2AFtsq3YEF/toGLJBU6mEaHhttU/cZwGVkwuAAPkvlk2jgGUw2YJPirUI/Wa/cRLqCC25bo37bSF/YZTErWS1vgabG1UNg/d9wH1hjweiCtLnEAVHHExf8YhdEIwiHNCM0xItUOEP/hLZbQhgU
#MrpEjKY4hNkKhJSiDk1ZLMvELRpAw7E9d6984cBCM0M3IsQw2vvvv25FZ7sfdwu6vX5D58xctbXOCt21cL993/MpgupDykeMsG5fFB5bQT/fuf57b0vad/OK8NV2fAnE+p/Hz7C++6cf/qDz6gZYONRcLa2FydXHJiZ7VTSHkEloYmnE5A4s2zBphly5irPzQfO2UpEkzW6lWpPocOgBzqZdiAq+sCWJqTKe5VQFX0MoHVgZoFEXlixe5XIFt3GLsDxYiXM0ZNVzB9ZKTGVmw5ID62bcbwkL3uaUS8KuUNcUz7PPvvvESxYszsmNaWHRrswxXqnIC4Y5N0BBYrLMJkwmkLVR
#q0kyQ+isnGljU044O5wCeS9g/f3bnrDIQmdZpqGJ0atxxSNFViCaQDZkjIBaF6UvKx3IgABVaiZIa23RqgfrUJx5xjhj5hEK8kIuB7D0nrt3funAIvQWWL25D5gxHtGpNvG9RkfHOFym08wNRYZjGGADMbY3bgzhGRFykV0L5DN8jMM+j0NlWIbnQ8Tz9qCfW71FHQERmmGaH688BhaEWHAc1LoTYZ3I6hHW+bT9DLHurWjoAdbjnZ9hf6Qf/fevgFc3wFpiWauTZU2c8lg9y2uRhLp1iU2rZogruQjfjGlONGWapdQ5VUvXT5kTkYukzNW05GqI79qE0pgYlaIbVSStC2W+
#A2vJSYBTAc1mdPOipCXBJDgVMIwmQeRSpC/FkKBcEqUIV6GTugrGdelz0hX4pEiUoVnZZyNXKEJQnqqC8bHA5QpGmEuMKtqUrcUxUKuWiMVFsVa5WRWhR49CN7302a+cR5GrMvXBM6x/fvs7rCUEN6Mp6qC31L0KSYaw6TIzA7DMhQtEob8rqxgCtdPo5mC8HZHGSATPEVUITS7YgUrU9UhakAqevgxefTCw0NJ85GinEFSIxqf6CIg0H9LYW7sKGOK7QDWotx5OkJCb9Ix8TPIZS43chLqKZ1BZirZ9LY5xUze8W94+ZzfsBtBeW4cvh9eNZ1AfbWnBFgvoMLDrPBsOZe/5
#eMDaYHUQ69gHul/cSeS33xIetDpXYL3q5/EA6yj/8eMHwOrrsL7+9puer/EE1lqPNZkFRhSoobld1a0brqCjC46jC099qEC81+umvUug6nVuV0v2MU/ODvt5s7a3Dyv7mN34H7diTfUa5wh9R8c+4JwNdN7Mpu7WQGvzrmnd7O2C44udA/fv9jT7Q/ZuYP3X8DZgHatDp3hB97LrQnXmv73N3RvnXe1JdP4PPqxeXtB7/A8GlnCovz6cSAcGGRHxQ68DYJ9snDLLkOECmhNCA5mR8VMfOOygG8k8RAWgmbYTYbyZtR5ESCo0gCbByDGEB6gAWHoAX5ulKUx4RJtlGN3PvR+N
#I56gP3O0zQlCMwwiHueh20IXjJGwaBqZG8gA6gSoOI2bZwwd4zCR/UsNu/WPdkt4EOt5gNWPfSfoNyKse0/cn90PQnQF9Y8//+zdwPr1z/e8slB1Yv36zZ/izdXjci7AvKN/9FdNGHY15zdE953nQ3R+FgcmdH08mxu3T1dVEUZCyc88PDDx2E94uKwRgPWBSz0jfkFJef8awBoRzSY5RIOLA8425IkERILzPTrC05Q6VbxLZPTeklw16viwNCBEordLXZlUSqM5DtJ7kKI5b7BTCqVxCj5MjtK8oQOJZKJHk3OBDt3X2C1jCfyJ4BVHHzWSKTCExDWTJblEUfAOMOSbnYyL
#Ehkf5sVcMiVgII6jA51L9LbPKniPOLgIiHXhQHzQHw1YJ7Hurmw4cbVHWGd5Fl8Bsl7dviH833/7/LPPPn/3Rqq/+9kvfv7H8ouf/fZvkq8he5/rn2kjuFj/dO/lL/2NyCNgQZkuH1amT7j6c24JryHNtFxQxiCPy1xnpPUcUJSDM/udWur0GS5W07Ujbu91DCWMIgfeuQUpNSckNV4xLgTtt5TDBqzB/YG9Mwi1XEnr+IUPSuMQFIIahCDUqjaualkuDDIdlNCbXFHmBhyQbtK2PIrX7rKRp4tZGUYeTD9QEKGZ2sjIs4cCYdy9gIObrLObekigF0rg4ebCs75K6tbpd9o+
#957p0/dO3/yTU31PpVI5b/N7/6p8VV8FEchaZYsjLjSA5nUblSoyDLoCItLIpIdcEg1diSnFSu0eoSlmSRU9DAW4lK9AIpL3CT6haNsCmIlBVthBCxMH99+fjJQPBJRgJoI2Lzqsvi1geWJh8ZblOQ5ZZ3u4eorFblADzl49u0BcPTgwJBz/9fvf+5tV3/v+v4zvR2Z6B10cDZ0TJI4u4msAC8gNtK0ifBcOi7cAijIlTZ4pACEzRYa263IPLAJZK7WEaiiXSShIZt1eVqAdu3KsVLTNciO7NgXIBrI6LJ04UsmvEUxWUNYATSl121WJjqGp4k72LSgmWaQjnSEKbZvIAYu2
#QJI+wi4I0A7ipu0GwnsJ4usO3O/Om8j9NO08Xd7JiYkGoCpZC/izZM9veUiIx65CxPuuy/LA8ojysAoz7k/xc/EQefXw/OIAsMaf/uTfVv3kp6F2HQt9uPsrvFO1UbytdLt7wHL5SEFTxUEV6ZSALDMFmiE0FmBFgEamtk1jkxbSsahNM9ETzVeH1UChJXAN7i5QEiBZHVaJTQrHjdVh9bSpgJBEJyCLuoG6g1y3kGhQtvGQlPXqsJIxtVdgBZYGoYGNEQGVCykloInq8qrBn6YTvGfIYGB8QBPHRoL+Deh4RJDsiRxWYNX+vlhn6KkWYPl4hhDTgCtzcDTocfXo0SFg2Q1H
#va7Gg5ObkXYfr41eb9GvbMAi5I4BK5+7XtAOHVY5yDFPTasUoQr40HWZ40ZilK75IHWT4URRZmogoBkWnPZdC/nEiwbiOQdoerUYMNV3Oi0r0HGqVRe3LDUU3ANH2TdgK5WIXcJpOqBBiqYCkmUOq0TQOWAxKPpO0RVYUd9S3XU66boO80n3JTWt7oAP7ZXDanppGDfYI5Yt5LqrbtNh7XmsAK03OqynrljD2+2JqPIz7k/taBB5dWF59eSIJBSmbo1pa2O6phbTsG5qMJXVNFgFeH3AG1zdSJxswCJ3DFguDishyfKGL43tpSQjECUYSOVfryVZlkKa2v6yLAJIUlhnGuMY
#3Pu8NIniNcwqzdDPuD8SiGPbDiL8K4LEdQeRfSJgZYqd2CZ4S0wA705cPWC/6+wkJNjfMk0JcUZibJvSGCJ7pu7Hujb4IKcsiXGUmBEQMs6wv4wc0Ckn3YPF2ttjxhPLz7ufIaLQZdljwVVI7IXns+8Ge/XoyRHAGuaST5NIxjkvRmWmdQOGy7KY3P4GkxlsN8a4XRA2jX9KNmChbgtY9I3Agm/mdsbDfyOotT5sSOaKEPTkbwxVTv6epQ78Fd8Jlmutf/76CU13H+YrAA8I8Va+/90oFhy0RpB3Szu4PWChXoXDaW+XGW+zzpyrsodnlv3mh4NWj89XXC28enSMw1LZMLCs
#m2mn5Fg3orJVohTlrAtRT3U74+YKzZDzbiPW+O9kA5bTLQErEWRHwD/c0H/IOPjytDoMrMCsq1mscKzygaOWUJ5Wll3uGxbLePA7iKuVV08sr44B1mho14qi7LOpElOSt2kzZpVMyomWLa1rccmyWTS8bDdgjeNvHwBWtOk4kaC3Ln5mPImvxPkHy6sd+3dSXRdYr9zn9X0bPK8CsdBhOTytoe3L4Vc8P34Y7JWFFeqIvITDnFdl3YqGX1a5ofrropRiviyqls9zxzTTgis+5ExN473XH5C3AyuKYNMxui6wCFARRMmm9wKsrxyugsEKoaNhSLg6LAsoZJRn1dMw3747GlyJ
#dXGMw5paxtXAeO2ApeaibMQ8r8CiRuR1LXIztbS698T6a3IAWBuvjhSJrgesYDnuW0L52wPWV2FQ+OZXhR5Z+DmziFpo5U48lneD33noR4MBV8cAC5VkZhKRnithMjXn+ZDUMilNVnasvKyIVqSeGpWLew+sX92AdXqLte3pHnQngBWmsPZWFO4Sa43Dwpl1ewRcIcEe+9CrgCsE1sVxwJqq2hhZGtM2puon2cwYpSsnnQt7QRXjUOip4sW9j2sQZAPWBqwPTocdlju9w7rSHrEWYOHoz8r9uxqtZ+tkux8NOnd1/uj8/Pw4hzVNV6Gjrhwml/TBzPN6YcZkDvfeXzXkILB+
#49dg0wasXywdAtZ/o8EKNms/FmvfYTk99sV3g71adPHk3PHq4ihghQRYrvQ1obTnFjg6jv9BDgELvvWXf7URawPWL5gOOyw87PnKnu7YM1khEutsZdXqsHwsw+8irpBXi86fWFih3gCsTe9I9DCwfvPv/vG3ALV83ZGv9f9s2oB1V3RwDut/9xwW6v93WEEust0vxAm4enRhcfVoA9ZJVZJrAOtvf2CB5UXitdy0AesO6wCwfrbC6qtvrCn8cieHjpd3WEF/HEaDfqbd0wr1zxuwTqR/IOQ6DuvvHbCStutUkyqsE8qvu+DKbVpCJa7H3QRkA9ad0AFgvfziFeJqZVaIdve8
#epvDWu3VecAVzl3huejh5rBOpV+/CbCiTBiWpRqs/JtDAnWX1gNwk2f5BqzNYd0ZHQLWyy/+61UIxDow83728dOPn3r9kbdXwV3Zuaugbz/YgHUi/R65PrBQqSaQqkJVQEtgndumt6oh6rOewSZUJoBAkm/AOqzbBZZVMFlvjm3YDWtAXiG1nj12sQzrZPuFPe1heeXt1R8+fPBgA9aJ9BfkpsDqI0jmIpso68hIMwesNpEd7YHANumOqnOIJd2AdVi3DawvrMlCUu0tgt7fZebM0criytsr764WWtnT6wEGZm3AOokGcnNgEeey2px20HYUgEA5tw2h/faW0KsqGwrHAQvI
#YQHZtp5+N8BCZlmT5cIaAq++3GFWmHT/GOVDRQOvXORVwNXDh+7ikw1YJxE7DliKQOv2waSDWIaEBMjAN4PlVVEgNwYWoJL4jSTaqYQYXW2UbMR6B8BCeZOFsNrPRhEcluXVs7ASZ2euPej3cTRocfXRJxuwTqGK3BxYw+Kwupx1UHGVuwT2QAjwqc4bCpuOnHQHprSEpgh3hEsxDV2AcElKuy172jsB1n++/MISa28bvwCt4LCe4eyV5dWKq8CrJw5W9uPs1aOPPvrk0w1YJ5AiNwdWnBOIBADPEg5lw8GKMkClVV1usVlO5ObAgmxkmYC6gKv9RMPJFISNRYW0BW9DO1f4
#62uNr/cX7lO62usCK+hnr/yA0IdirawKOnv27Okay4C88lPtr70b9Pbqk08PAcuY4Upm247vmkqJ03UDRzed0mEBNZFzq42mkEjVxqyGrIW0AYj1jIkCFQWhVCQkNIKpSlcQN6pNorpBhLFOl8BqrKb1ctEWBC+oGpKm1PU9I9YhYD3//MefXw0LLar+Zy8UCw//lvCZyzERcIXFLq8eusn2Rw5Xn754O7CMljvSG7GupZxcH1g/+CcPLIKf9dz53/e2NOfnHhKWUxVDPcSVBlVZPqUDlJdxjjDKdRKxqFCRyVIimkIBm1nS54QR2cBcJujQ0nTMbHU6MDrTdGRVS1yG+5HH
#XRXNeTJ+0PuYHuGwLK9+HIi1RDZ4eWR5nQV7tShEXrnx4AM3Glzs1YsXbweW0U1vrtQ3G7GuI0muD6xf/rM//xZsOiWwEC2dhrqETKcagPRJyyuZ1wIiYB0Ab1QPUnHgl2rJVVhKKJq+tS0B767lTHkLUFUMyzob6njJ+QBMJToCWW7A2gHW85efWZNli0WWWJ5XX+5lrbfAWmOvwnDQIitEtofRIPLqELBkP5krTb1cgTVYjQc1rAXqCNJd4xnDndwQghwGVlD0S7DppMCCOAIYaFUA1ckQQzxERVdlXZu4xU/A+4j3AOnAmVICa6ApyxaqlmhsEvWCDBSrZUHxYgWk1EBc
#ehrRxRuw9oHljt2JrICspdh1WIu9uvCh7Xv2yo4GF3uF+tFbgTVIs6tRrnyY5nk2HkZ728t4zcbnWjWDHoPMG+kV7g7PeDMGg2yT6c4x63fIjrYN/G4fWExXsoe6ADpAo3NVQ/p1DqZ17mkqxJC3fVTnmvEmmTm9rKohLrXwDovourik7LKqh8iVsagqhSTTsuhZ0kfQbsB6DVifvcRjKZawd5+mcC/bFw4Jz8Nsewi9QlyhvVpHg55XL44CVsF53k0jbREXzujMQtq/Jyw9QYZcG6MqpJbK8hVHWOg+PGCnepiLfB48tUzNebFeDuVgFDdXTcaK80azcfBd+Wah0/evPyEb
#sO4UsAjhVZkAyyARBEQlgBCRAF8SMvPSXmacFDWHlAHNUyaqFEhRMkZE5KBWCR6LlttqIbGkVRnjhbioKMScAMs2YO0C6/PnjlnBY2F8w856QvyESPfXVw4G2cis1V4FXL04ClhDWrVl0kx6MNM8oRcaZyEvJzPxZlrzpw5TQ6ppktRg5tXicsCW4zTZprmcjUHvZew313y9p++XtKxWhnMpq972jd99OU1Tx8y4thmoaJtGUfxq7CXs3WAx+U6n8b1Lkw1Yq+5KEgofohDSpO7mN/VhDct13/laeXU7iBYrhYSl0W7H9y+3xQFgfYa4shNZeFh4fe4mssImM9+IxDrbDRUN
#wPo2hl4Fe/VDxBWeRwGL6vmyyUylx5LVU82FmkVZ8G7mzdzab8Yhp2bDJJkZTJem9VSychxLng9NkslGTrowdSW0FrydOsGVsY3lWNa8NJZ2NZuRg0ZyLs1VWZRK2Q4LViMGC3Fp6aRYzepJVUU92d77qa5FqYTQps9ZY8b3rYx8Q1uar5Pz6vRrCSNgFURkKQm575Glh4D1mUWWHxc+x9MKwxuQVnvrn8/WwaC3VyGy/XV79UPE1ZHAypQZ+2ygqhC6HRtV0UtBuzKbhNSsa6htM3Xs0uJLMmPbcz6UeS9K0+g8H2kx5uXc2dZZq5lsqc6aVhlLoMIkRZc20zDxeu6VMm0m
#27TrUixVKmUkNZ3yUjPbxlAcfxod122iVFz3QqiCzowpmnWCz7zSVL5vj1WQPW2JVE8i8j6BtZiobaHhtR3W84As67EQWY5YfhLry12HFUKvwrvB12MZUD+yB5bHAatzwGJKZo2ZVMkz9FYTVaKt0/9j7/xB5DaiMG4YECjJkYCcRIVFiJqoVxcZzDgEESKcQoWLyNWlmBiMVXhjiFgwhBQpgtpdnDqoODAcB+rS3ULKrVXKmOnOqLnCgst7s5qd3dvNLbte320u8+nPjjQzUnP343ujpxENrBLp42W+3yKwoBy1jkddv8kiz2+DtKVxk7s8iM9Si1Irp37BMXKManfUhmEz
#5l7S5N5eFsZNE4diH8VR0yAQR7ZP7XAKrMKtWz/N3Xbsjjl3y4CdRfQs80dWQO24GVeXqcxYlP5U/TuSnq3hirTaYQ1wPRTUEsjC9ej4/Ce/lMOSs17JZ4MqlwEkafWWIWHkNV7Wgq3JnZw5TcDaGmiRxX5ZlNgMv7drjzMEFgcGOawsqsQroZuftoCqwuFB0jAXmldN5iQcgVXBlSkAq4m9hp/5KZCujaIwxn0ctY2HwHKyohgB32jQ8qYpvIoDsPymdMZNjcBqo7BJ/ZGTF8W4uly9p4G1KA2s66aVwEIhtA5xQYMFOyDW63PEwlU4LPFRnKmEvRK5DBJXctt40D1igVNy
#N89Y7KVOTu0mcDKKLCptxliNg1Bt0wZRLgbdKW3BcMVl7OWe1wbeiNlpYIu4z4nTZJRkftRgSFg5E2BVleexxMoKO0mcMp/srSTZy0qXBwFcqq7qkeOzOCncinsALF5TL6N+47M2pODsuEdFs8uUb2hgLUoD67rJvFAfDId9wFXnswawCmYN0GMJZL2cPCdUIeH3s/ZKhIMqVXQmHtzYYVVxQONxXSWjLAhLngQsqRmj0ZiznOeUZjWUYFfnSZnUmH+a8joJolEVUcZ4GaQ8ptgnr+uCUgbXw2Y8y+CSHBpDF2hP0wqvVtQ17POaZwHz2RhaRkE8FtldUUCzUVLVSVEyIFgc
#xBVnBc9SXiRQi80uU4mhgbVEGljXTascVg8WySuIDCdJDodHKiqUuJIOCwLCH+fs1SyvZDi4qcNSSZ1c5CPAkUgpwFO8HotsAiwhUniNZaiEDZtCHXbioo9oI5rLXAa4FjaW9+Ciuu72o7Ip7QJrZUopFrjoUtd80kXcGA7wGCsvU38ZGljLpIF13bTKYfX64LEewQLqmCXWo8Hxq4VRrBvz9up2Z6/UaPtkkaUVr+aUF72aM8aS2FSepvpFYY0sqqZdQTXHOiHVfDFltPQ8l/G55qLQrQt3xsNL1WcaWFejRWDpB7Hb1XoO68mTXr83RD1SNqt7WHgscaXGsFRECNHg7XMP
#B6XFkiZr9cvP6uiKX34Gj1Xt8sfvvzE0sJbpaoGls6a2IdNcC1j9J7gOkVq9jljSYk09lnJYU3elcq9m7dWLOWT9p6aX2em5In4xNLCW64qBZeqped5eawGrD0JiPQFi9QFZvUHnsmABl/Xq3FPC6cPB2/NvDspQUMWDuK6cwE+V9QR+F+nDTYFFOv0PZ658V8DSrxJsW4a5BrAODp4f9EHIrB6EhUKH0mZhCqlClgTWV5PRq/lcUVxlUQJMT5G8HQXGZsAi739x526nL29pYm0FWNpgXS2wng8OQB2zxPC7GsiCuPBYvv2sHNa9hXmvFK5eSFyJTQNrK/rB2AxY5Ob+r3/8
#2em3Z3c0sTSwdlFrAWsAGh4MwWgNn2NwiKFhT45mAbGmUaEICm+ISdtvLyQzKG+l8LXEYVUjHfitr7+NTYH13e/PZvU5ma00louI7a1EFo5WiOz2i3QaWDsErFfHR0fALEAWaNAfIrT6vQEg63B4KALDYzVfAwDrnsoVXeDVwpPCBWCNNbDWl7vhvxP5aP/x01nd7aCg/kgWREzLNJfVKaKsfkRmrWq0eE/VbAfZZc5pDWDpTz5uH1inJyevXx4fTY3WsD/A4PAROKye4NXEY3XEuoHJDDjarpKv1OwMsKofLGhgbUORsSmwPn38cCooPv2aTM67CaOEOWQJSvbSJIpJapEl
#GDrX3CROtgxGJkv3DFMdpnsXA4g4ecR8m5FpD8vYLV0ALPPf2GQYmlfvBlinpyenJ6/nfNawD8LkrJ8Esg4FscQw1g05T9+8vXqxzGBpYG1F+XoBy6xR+WRf6dv9/YcTh0XczPcDBBYxzn1KzyRBQizLBGCJ83P1zCbdkdybtnHuDGLMS8ncCbwYFuXdRI28NHaIQmKbDhONJjwVv3OdsNcKXRGwDBSBAuxmvCEhe5ZJXHPX3OIOaj1gvXnz5hR18lIw6wAXkGAWPi9EYsmoEOd0F6PtPy8fvsJtbuh9CbDmVM2o1lqqj42LdNG/E7l5X+rBrVsP7j/AUXcBJcRG7IehSaww
#DojnETcgjk8Mi2W+4xrMIn5M8Vpixl6HEjsI8sQhNMZ2QeyKGXxNH2cIDi3i+WFkESeKLPBoSUaJG0UONAw9YpjMtEPT9yLa3c3/h73zZ5EjOcP4QlkFZbvPd5SRSli1hlLgAsMFbnCgCuQSiJZRg0ANdjLG6QQ2VnaBQuN44TD49Ak0gUFwSMwHMGpwOHFn6g0WBL47JQou8fO+3aVW34xG3lnvaVfqp7urq+qtPysJ/XiqunfG0WzO2zxWRihh7t/z3piZULHKRTdAcEIFk/uKOpWVRU8k8l3ofwNWCbMp6I+bOJ9V8/mMIQ9RJYU4+yF+iuiaxCg9nsOC2Ga95KUhPSFk
#asFnwWV98WcQ6wGI1TustNsObd644nOLw5p0PP1Gvk1qLDnop3fv3Lnze1x3r1y6i9w1wVFVzSyAVZlZFLNgquAq+u6pGBAuZllAbZaXuoigia1MXqq5LXMzz1WMunL2vsvnsozW6jkIZsG/Ym4KtHJOY/gw027u/Fz7+54Ahnm8mJdmFuQ82BkoJKoUmIc/FP4fx5F59rgzQva6q8wyUigjK/PuyLqzycjOyh5HQgjZM+64OyN7ni0Rjq9N2ZvsqF+/f+D1/nxen/fj/Xq+P0FFh5fKt1XFKyqNTL+ZRGicqyFIWCUQjttWsqZpma8zRrxc15S+Q21KU8VUnCmhZaXJYxDq
#QvUKmeiib1EmRoJgJpjW6Gzl+e8MbfGlJCqIH/zvSjqiH0LdGhjBdo+WF7zX+oHAdZcqhS4wU5qgU+LKgHabTdleK5qucRd1G8tfpQk7Pap62eCxu9QcEvR3fO/lwF/tE9IntEV13cAyNjWYWYUtAlCj1M70humz+FOzIu5KJkft0chk3IvauJq7UZ99kv40p6WDimT5+8UqEzmrJJjv5zDx+0dvHm6OzVDfqSgX/z3Dtj5YSccz1oLjcIVGSQB4VUwlAszsM7u/Pc2cM+Dgf7ijSwK+Go/fjMLayHQJWwMeWOE/J1ILq1j0IB2YYgeFbnGtxUJWcpMFRCeCg21IzQbtVi5Q
#yadhcel+tTZNmfCSNvcGHi7V7ZXmQaSDGxW0Fl5tVWGlm9DtK3d8d5YMIvykndSyPcD77w+9oYXrE6pK2rhXZUXM9zLVwmgEyA+QKuQmzLzXAwAsPUHIpbg0b00NmAWpkhpXX62XVK8GGOjGda/y8qWOkyK1w4xTwtbc+DTLUdLsLK1HXRrh7pkjiAcpG5nNVNC6ZgNZxXS3kkUpY3sR3brSB1zpwllY47H9twRBGwXLeBtVG2S7wPavsxx2UouML2zq944/M71XhWqk7xOsgOv6q1Z8tR8I3c/PUOG9jPSDDspvSBwQ8dR232+bvbhUxtz1kHnExb+z16lYuTNti7ZX2mo5
#FiWb0pwuvA0L9dlS3Jo9tWbCqaTNrxsy4YrEWuOt/sv65iRXpgKkzPAyfPmOXxeBocgPK9g05a0zfsCEwxypAklyjpgDSOOkNasyH37BMdj6dKLMyFOo4akO3t3fXyWFm0riHpGCySxmfb3NK1QVTNed7tE6YrwUR0epcasiNhTvJ17S6m/F1TBGKJRF04qR28xS39Zl6l5rppPKZrwNH6fiCxK1IYU9t34bzUqFpbtja3qxmt8D0QA9biHtnG0NkeOoIoWlvfKH802WCTzsqdLTviy+C3z+070CVzEjFc1AGG14Op17ouRLRgrvcLDsVW/2OyWDOT4+z6oz5wAnN7DIaUcA
#4wpRuiYiPLOe6nmuP6P8Bpzj87RfVoTdXU37MKn/3NVunS2miDeuuKr/UExNXzx/Zrd+hluCeV0/NZAWLSMKfKcvKD9fxGzmqeAwpqDIX/6tREhnVcU3jhLHkjGQrS7oSUsC4rsb9nOeL5U/LwhYHhtrlE1q2D8muiSCTGlTUxsQQB4NJb8DMfAlxPleBB/onblc7yh4+MAFiXti0HMiulmjxBJjJffE3ChvwopWfxqaYhGr4cy3jS97Pb1X1E+uCeayT3cxT5zl1aRvPiiLVuTHhQ5esbEvndvDljquukXtTc/hebY/w34EVaYAlMXRV/JeBHgFVf9vc5Zzi/x3w4Sc1H5t
#74iAzwOm0635F7raqWmHILu7iSQdv5Kuu4KwYW47pvshyQNc94MZTozAf8Pf3nvX3SSD62NIOPGNhXwxswHdEwCd4f6zdns2dfHb68Hf41//uU1q3g73xcG5uWU1h2NcL80nQ2bP1ndIOEv0uNK7dXiDs7bH/ti8xnFRrsxcUha6bmsOep7BPvV1klBRfSZofUUDQ1vVP5WFjU+mbclVKiFj9kvyK1hd/m5rfRwdLh95/rPeZMh+u1VM8J5gSpZGklRVSvE2nVlPC8QFUwqdeXPZIG/74xzXrkeJfgptkAgODdDq+EKgJURhHIME39avca7cDpf7bPkuEn0vrnQloXjtOG5P
#LxIKPobSl5tsz/I9u9viqVPqgN8mDRdYG/uj3vbIZdaUXZPnnks+ZQH8odpEvomK3jnn11Z8jIZOhA0ZP3Oi0gPZ+wzbbZ9b7nxhjzCZfh+lmrxboJZrwn6ueaWVeye39u+okZfatEEvKG2c37XOz4Z48ry0BcCQkORhlRqwlOvcqxjldH+ny3YZteR1gbw/Ay7ZeUH92qumXUiXixTN2Z8N008Ii3hpPA0moaSR9g0xeThQECXprpNmbsfkxOwO0+khzfhiZmT72ap+nuJhnZVhC6jwXkylKXvkZx7g7aEJJ72W1XgovSV9cwFFvIbzy+24AOOGTNfnxg300zixOQMexumb
#eL+xEF8vy9br7G+s2EWYs62Ih6+XjW8jV7K64m7yaaIuKElUiMR1WNuz7u1p3D0S14TZEfUvKgWkuvpeyIHX9DV3Y1P4Rknd39NpC7mkbEPB86/LAibK4FwFIeEkEatpnj8KWGIVzwpauQJfJz/7Jv4uViJpIj3iKc+zc56Tp6d/x95bP9cL3MjGEGl6dbqPEuCdwHsioHZ0nt7UxxPT6FbZeVuP6KhvvlVKGJ5JrwjBPXnDPNfGzhWTrvMHcj+o84s1nJkYEqk4HAjxCQfF343Y73kHz4fkIEpJjTjPedLQzz+IVN3asVeDesGZMtV7AvOSTzl21GrMSKYemKwsK91pjZVz
#1rwx1MuWdS6pEyqRIUXPEbZh0fKMpFWL9sqX0goYekbAHfqslcywevSfUhG97BPKWDkOSM7WmuE6kBUtY2YzZUvi+olEvB3fkc09RXPiLec8XqLXyfVoihqWCLn6EqhCG0hpx4z7z1K5p/6SYO95O0CO1BV2A/1/zV+pyaMl+1IryzjPR/3fPdoP3mmdeo7YHEkpYD5sY13GS57P8UwdZiYzTPFfgh8fgrZWJspJQGlnuMWL8GLlL2XKGMtT1v8XHOlEvmOPdjYbcFU7gzUWlAf1VI50HD3yg0+kHpID/gn9KqYtF6kve5HapQ1KcCLuMP1rgajeQD/q2NOyBhzvOx6Q6O0w
#Yl520iL7CLHk+YYG++TajfG4vdzUMi4OtiQUqx6410u56KupHUEQeFFvuLTQGTEVbjo9bGxk2SE6cNWQLbs1v9md/iT47P3E9438hTZ5aTNlXGoH0qLtTyZT4DdGQL4/iLbz6vdsAnzH2mQ0euTT/mnNY+W7S4zI3O+Mof/c+PD4z/DG29/3gxyZZjX8+o6izR2sp6C0M31J4Jb/Hj9jmqKieYZnqKBXleCRhMfudRVR8SCfqT7msPhJTqdOHW4Xee9DBIhSNZpBJ7IQwfUlrbQ3QtgZweDM4K39KkLVoH8hmlzXuePcIW/p0XsBxzTTr1pLByEyQ7THXTZ/rjsOQg7akO8H
#0M4/orAsilM072e8IR9xFyRd23XgjXBvg/lyOdkg1OtJKjFy1WCCAcRa7Dzx+uxVGLVdbK+wTtr8qCLeXA13gdjfJ6QsVK6xQIw9zpja7pDv0Ebw/UGImd3NCNJQTaBjJmWFGPb8kHeBY6rC2z9bqQb36OzvKWlGdyAZARn+obpMPU/ohF2jeQHQqlyb1+99uxueyLyn6JqiqWhJ5c6YV3JJSN/F8Y0hfHtHaSIu4gpLoI3csWuLpCPyq2b8tx0/5StUa7cYQNggB9cxfHH5jWxdqURAHeoxXaWp0fdcHeBftlOIPzuUXbyQn8bA+I5kl/Q/GdS3CFMIzv+yyqTZD84kmkpA
#ihd6wrFRhG2LDhYg5h45eiUnM0acFl68RAH+d0SYDwhiWlxkEtJi5bYKFvaI6D3dfvZK1Kea5YvNf+qQZAiUsB02hqkmH9YVUytMrM86/Mr11fmFWMgn7cnJ01AQho2TLeZWlIrn6owkf0AyznpTCB7t4vUFDq3F53pVkCxFhL3PjXj6PkOQ6FVxO1Z4v8jTeYofeHdqppMng7aBsO2QPqYL4Ugyc/GCNc06cZUNlq2TUkMndm27XJJV+T1DxD/FM+t7Sn1q4+Fen8iKYrmj2XtMxUOh8+lvV1FZWb+fdnpgVWtxuo6L8kNYg55phYmEU4OgS9OqKW716fUz0Yx/FsPph6vM
#GNvZY+0l4m9FdlOAr+54Bw//Z2oUODFmjKp+9t4PdgXH9Q2GMWXOTk26uMXDyQ8mTesz6Gf/SLSTlYgY4oNVNbsqewUKdZV5JNCfBq33X93fQGd9rXrhvpGJ3DMh9b3Pie4+CeEBEf859l3RZXpRSQkixdcKyEihPnCX8tnHfQH9iOGFFhl6+0vzWhv/6GtEnlTZ3E0O569aS+htfcDOp2KD13esF/pEP4opCUsnV71W+Vdy9O696O0tGjn27I7XtQ/qPyeV2uZ/3TCpNLiECNcyxwfo0DSZP5eDGEDaFWK5MLUOECvCdkBBkL/6eR9xUy2HxVIm06YqedPOxOMBn9QrDVbN
#ZJaY4iHVJUXMUuo/c9uc2CXJolJNEVaVqxrx9jijNKAuIETVsQv19SA6dQYfKGS09Ee2RUG5odFftMeoOzU7wWBdAP++llik2cVS2Xv+pOMxzC/2oykh1fNOtPAs1yMlTL2TsT4NgcpB/ntm/P3EHZmXMe5lMaLv2i2FH/Hdespn91cq1J0G+o0F846ZDfL3daHNQhYc4Dxha1wYf2K1+1NbThnh8Xj+O8fpf0b1m20x6lQ9HXtVCo40iOFvNC9jIRcjo3uyOyFzXF+JOPdNZDaKlycKKPyn464nnFYzprCHVUajAzDlaBc2AP0lrEVmC9XOxKzplLZ+ESqNGhJTDe6kiPDV
#mQC9lbW8tTKOms3d+tRwNs7aumklxna8NjRiR39SqRPr6xd3xxRSseuujt5ri1LDNJq/wSJIFcWghCZtea78rMnpvp8r6Kt9O9lWSvVzz8YXFDswuzDqr9DKdG1lPUh11bQE0O1XYJgkqGC1vSZC3f+tpyq9a3serL+vsin+tvcvpULh0wnd1z8o6ycfXDbZtY2tTXGnMCuerXN7xRJ/oKP2qw3x9zVLIvO4Mwwgjnpt+OZmQNaPfRdb2pzp7crF/+SyXQOtARn6lKhOk6v9vj0+PEf7l7qmJrpAe1ZTI5pJcP4Y/nVd6rApKv1U16zt9+Xxul9ZkYP37NXxAmqTgAwkthEU
#8Twg4N1YgmJUGHtJ1Hgfd8Pgj/WhTzY0vSllMc41D+dwt/6W5Ydks/yJogORstBRck/YeMJ1YzU1abbTXzQWTFjeVfWtAbwvM/VbNjalrYSK0wbcDAW9JMTXbn6b5Vp18F/BzbvBBfjZHtC+//jG35P+zpF4LgXapOh+5fPWCR5y3avHuq2AqU8TEwdWw+oQjlbfOvs9kbqghSdezukqLl1qXcedIFWmt14K/cNxgviAl7d6XMsJRanCUJqVLU/Z4zsGuNbX0XxxT5rougIFD76tPC/sLVyrcSLZN+2m2uMGlUVZxbGQH4l/5IP/VbYPa1IEsm/E5SQPAf3hmJg1KNgHfkDA
#/huZ6YV2eyxG3R5dllKDP/qFlPyfdNSsAXi3cfOc/FO4xdiOfyJ3Py7jShZGi1h1uO/bbkRd11HGfVHeh/63LGd9MPTin0gGY+gIu12UR479v2svp1TuM3UjBot6G5j83LkpspeUQju0Ttn/5c3X+nde7WOCx+m6yVrUsb4C1iR6o64ky8QfVF/jBFNX1oYolR4mARJKzxPL3qw+CdVk6hkld6h9U6X5ylGtGr1tNnKjtI7dbf6Nl0sa5fmPpMsVvn9rodRt1KK2nSVCWF4yKOrO2vbmZuy/Unp88spzgmVxGJjRy8g01uOi31JL2bacGBAa0ZWME0a7fefZGhiljrjIVRnl
#k55HPA8UlmsZpqR1ge9nt8whCm3awGhyVSZGeSgNvz5c2+klxrYiRvibj0dQSiWHPu8lnu7PykUMH/UPPVyPdGGdttbwvhG9jjyEs4EQsSwHeQvKeMwm838Bi9fykO/xwkqQYes2JD93xm/IuV8IfKmgN1AJoMrUQytoQIjoSt4PjXm9ay5MHkuUumN3X/Rt8Oqw1TdGwj/TmO5bcF5uiK/Rm6I9SkdG5xGku5QA14oxU0Ign2h0BBb+SK03EAyjieDLO3FZNfGC88GPF6K4k8Hft0JTCBGxtR1/Nw9iEAIbl9PWj1si+OKoNESAa2zLoB0Tu6h5hBT8k5I/fLkaXne/peXy
#11L7F6qen79+xj/ifrTw9tjujpVknvLCW0oCQMqpFffj+oIqZP6n8PXffN7Fv8ePe9p+n+/f5Klz9l21nfoG8ImdJb6TpiNp989nuDBU5A29TD4+fboDC9J9c3VR0Vu7MZrfEXB0bL9zeJFI+Mvq/xjrZvec+++n9Ty0NzVGH3ALxCHDx9j3H5/CKt9hmC/Q25yn9cIJRBAIpnZh2lWn7uE2j3xR5OvzsAghDBL/Sh1NHX0DJYJNOx71yvwcDkVfbcH8m1+mPL6CtuUlkjMGnOxgFwRN9dzb738cFp7aGXclguNh2Pbf+0RVztR0hnljj2/qmhua7RJp9vTX39u12Sjayv7b
#Cjsmku6png22/BS1Sn9/bXkcWjDepTqjbJwheiHJiJtp2hp4EPR34sWTNk3zYOONg1HlwdpW+nHr9FsvOlRqbn47Wj1aarsmMEd94B/k3SsIOL2zGWKDoFAq6BDU8sKVCBJvC/WeeyQXRT6kohIGbG62BqCsd7TUSoMYFnkXuDm3qSvCr5/E+WNe/yEoVFz4H2PvzoDfZoypuj5noEUMGMWefn2yxD4ZFRhps6JxShs7fxFYssw/GdU9wZr6w7U0UId08GLStWFuxKFWtfKpYwnr6uDM4NHg0RFNycMAfZMnhOx3gZGTUbNCCm+0vmky5j2LpRhxADvVAuSGvbkffotme6L/
#Q3XjC7FSjov9dGKb88dqiZeFwr07dz4yDo/xr5QELwh91yYC4sLKJbZ0v7k9CuV6QTIS2rFkq5y8z7tfMLWgnAGqMHN94PqOlsbuhs2wyjaWRRRoxPlWETSrnvWt3rD/1tSOkdujSLuPrLsMSs0dHnKf2NO1actlC0X3N496e7ec683F0+99MMso1ZfXFeN9tkBxO2hi9nGEwMPnI1UTwXkbnM6KlkWIFbfyOcyUDkb7Cctnrj81D+aWntwru1Dt+mKdLMS10Ha3LfPFR9fWuPTyp9dFIjQ3EoiPmzmYKS+TlzOngRy+vIE3oY/KfDNcA8+G9V9ySzNkfHPOTNRY2Odrjj+8
#Tb2wOG+1YGW5MFXNXM+12G38+XWIUjZ26uwoS1DrqrrsxUmffh+rWB8VSpZz9LDPoNp3QrjO/BvMu9xMfwjunOrwPFUg1Q4THqVBfcyahpQ9E68Jk6y5kBLdz9SI/K4/KKZaKW0lDc17wfwrOi08h5p41VAvh2cyZ5n9u6XDkyFRAiW5S27U3Q8ElQJBxenkwvSUEiJAEG+aaQw6zBwlQSdj5SB7cuDfWnkbC+9vTzNXg8TFAQV09I1Xk+5IkLhG0r2R0zt9lgl73eE93exuBX56GsCg7jHsEV4+boam+V54q5oOY1SSD+8mIY8Sq1V8BjHUmew5q9Jg5S8yFsg1bGxjEeeP
#ECZFTxaco6kx8A5xXa1dgNIMKTiPqXtT6maLBFF60iw95MDZuV1wKtSJWl/cGHUE/oUDcJ+BK+0mCmGFOMBDc8nqMJku4scOXchPYHJ31633c0t/BFtnDysV2tsj0Dme0bnSWDb4p7XPv8bir1qNHj+0UrjgxLL8IJJcJAkc7+EOo9Cu5EfbJzXQqjzi7WlYJ3EIQdXIbKEqHv3n5oWYLXXPtmCfAoM2Qr9JyO77WfI1p0Kc3LCYEUpIXeSCwNILTAFUnL541BkXbfRDmMuMrXeM6/jHdonFEuI3xazTf7L8pXIL7+B5BICLqlAsFbhpxgOX0xJ4yA29s+SvH/UeDKEWEvCB
#q2GKjLRJtDPYIlcJoVac5QzMlTcD3ezt7ySRKyfkMG3MEx+4zCHqhXDos54joaQBxKAhKa+fVqwNlNMwkPYRT6R84u2CAoHqnX4hYbwbZ+Qd/PE2qX75T26Q0WRyozuOA6YNGY8PY1lkqKvEYcFEIqINaGNKlQRL1Nql/Y2INa2aFPmAJ6F99coCZ4YpOOM+ZO/uRO15ts9MY9Su/lpysIrFcmMyKCmiGBuFhRpn23U/vUgQDqhfDKU0SjPbp8RGwCJkNgUD1naJiQH10hYpD3ZeqZwBbhjMHb/1n5QOgBWtcsw0/lQqCVgsPJt0bURa3NAh29BtaEsr6Av0x4uxBQYvJMOz
#Vqmg9FKZ+ipqJ5Z+rT5gn4+ezbxkFTlMJ3UMQGrOXM1dJR1uqqbghxuPU4gyGNhgM9vk479P9k2rqauCPTm94PyWSYp0PdwYFSzBAJwVw9fFCjMrYrbGveG/sa8MgtZuQ5aQqucAML2kzqSM0ykQJlIMpCwGkg2SIiRpqpMDqWY6fgWUNhopBng9HhYEhQkPsFhd9hgdZvcK2LidH0mI7jBYKBvph2V/nhCI7aUzrBVsZUmngZfG1MLh5QIg9CMbOmq81g1pHPCUT5zm+V1AeYwZpA/LrOMH7lHLGG6NBZiNa6TvGAnAhaVjgTp6cREfYBV6fBTQD+g5iTDT5sKDZ6je5GiW
#gNWRUz7M20qckcWaQrEWm7n0TKdnb2KXmP+fnMcpXdmsKe2HXzTADl/frmC9YPfuxZzcaBsrYmaCaaSwaaUBPL2WHkzFxc/Ry8KzQwH2ZyhPYun4Vsw18W40ARhgGt1SyVJd9IpilW/G8s0Z6jTq3MRzDXImuCKhD/MxQKGJLI0sQfXjSIMFoDgFVqiPWwNMAKZiiMvgV6cpfEZPfthpmOk5HRa9NITpgTJ7V2RNPgjzJoybYXo1PE+fB0SzhdjFCptL46/fCr3hsog9fcU4nGm/OHRNjDwEOJNVfrW6xNVIKh/ZCCP+68o+4ovPLIA702KDJTkwutv1/9ld2iNYpRPs5QpB
#9dt4EojTbbKd+IBTLZ3E1494fcKA3vBFRLoqmJw5wUVtWcNFDQ+Hiad9JtSgcBNBm2zx6i5On78i+CeRpkkpwBJZ/P6f57IC5T3vdRqO7VPGv8nhZ++arwnkGbxMcH22X9dFnUcCf1Je7TPo10qGo9RxVeOs0lJyTX+tS/NM4q3a7chxgGtbp4VZIb48vLTh0GQIrDULq3C1rgoDY0Pqs/zCweum2WR13WDjQm5uaWxzBFo/dh6YscO1AmgD9xF9Ra2z2sicoDLMWrYLJH3EzATVZRT9VOaDCSTTnHZmG1mVAYuDS6jMeyhJ+hswg6ruMo7DNGVZ25CoOdQWvqCl6ILgVi+u
#hkZHYRgH45BiIuBijnUXPDV8zDEG1DCfcqVTDuR/69WD5KzxLG35xrRfniGxi+A/aPMaA6jJmb1/xIVV+xA9pnqS2JX9pjF1t/7itker9D2+5x5ypvw1OYMurnfAr2zfgP6hurezDQ0WJ8LJ4CU8vRKe1Zv6Ram4hh+0YzC7L4im6WIsAUb7My4XMINxcN/V9ntT+EPUucF4tZLvX9WR8RZdnikGuD8ZZiJTsZ0BrpelIq/KumOp1jNeNCaHDzR0PxuqhUJp1mfrr1a5qpdkYeOWgU0POjixdZG9P2I/Rf+eWt73MVkFzoHjXNPuInPDYfNud6j2wE47R6jXva0/zFyzkjXk
#AsxaTCyEwf1o4UtwFdWIlRR20yNit7qOPAzTz9E6fk7dyhIbPUIsYq7qsbEXL20Gr2ZOFKfLVVlwVYVJzEtWS57hgp/2Vbv33EugKgDQil/agBIiUN2F3nDj6y801Titz49/CI0ggPcJSIu7nPDfnkB5CD8xNPaUtvzBvHi9WPBkcpeWfbiJ8lHNKKJU+27U2qr7EywDEOohx9wHFsl4aLZpBuGHwlldWMFjjz40cdMHKwqczHuUGoa8WW/e7wPjuusXdnyu3dxafhk/TER3IkjhzyBrwG4I6Kd2XDTvcxUMQAni0vyRVg8iDtB5+1vKe+mj6CgCke6Sn2jbUa6HiZHFd5pg
#kuycWdHTg1Pqh3xVbsLZV74FzzHAkrpU88O12et2uOctWs/LrxhpFylsWVPrldTtyz9DV7BrN/OBXRvuCcVLL+Zj7VnYZfJ1+tH2OkqUCoFd5FcBy2K5RvSl2a2k8CS3e03LPDZZV4aGVBvBQpfopl+w26/AdeP7QOHvEhvI5BugNOLkzQK4GBiwFolKfcVGhWZ/k9qf6yGpk0IRKdz4g5/fRdgFH9PyAFo9v6QVug7KGHf5aRm7JoeXPHyro1UICIIXEmoOU4BfcLwp3CEdfELRrUaRpcwuIoJGTFO1lBn9aNu1dO0CYACm+Q3G4XX1WC54WDBDFk8WeSq0QeYfLdwX687k
#qxYr3B9jJ5VrlS87twzEUtnge5t1MWMRlCpaT1KLDvXjKeoLks18AVB8fKkw/xkJbazxqyl0AbAoSgQqHVlCRDMkKEaWp7uMltG8/IYw1IMnGZ3C/D7fODUaWKXkwiwqaseriSDxyCEHliwoChzWN2GdJX5dJxkZXdB1TQRhFbLv1odQ/Cr5MxQQPYRPkObujCNaXbbWnJmKnGkvACcAZygn0+JFIqccVsN7I7lurn12oh1pWGt5nS6WZ5irx2KVkqPq3Sqwbf9AKZPELL57qDx92vXAW8XQGi5cVil6rsjSGJlC2cSqrWh+ZwAp1WzAUjPo9fEh3cIzhDTP+P3IE9AgErGc
#KpkpFAXKI6TygpQgYmKAp7GllDqq9nU/1oHhEk42nHgMlyz0zQCAJ+OJYaaL8qY/btbtFNZHvlFt8rguGClVg3lHdI+B2d7QJMjpla7wylT/eJ7dDIIaS8h6w80xGczjfk9ehcHH/bARcOEaeGSuK95M7eGL/76D8WJaeiJT+r6ncEeWKT+sgTYrmpghAvLRet/Sm5pMT1QmpWVAExiGm/fZfcLZfRcmdHXUXJHqC5fmJRgjD3W6GueH+VBz1ebx11exH6WCaWJUbrvaZOFreDMsx3AcfcXPsO1kZBwwv4IdxOTPma4j+ZA8WHzLVeXwh0gczIJhSuvjvAv2oUvk5exPYMmZ
#9uvetYIVQOBqoiN4ge1WF2Ale49NIcJp7WflWBsqRQ3NXComYkKDYWIGFQJ/VRrT8eCcLrYFLFn/EJz4GHYiAzArWhDod0TTlpmntiPN3tD3MYSZutaRXmzvURUIulnNZm6T0Qy2ukJQuRrttqDVEurPZw2Jifvn1xEGyTaL25x2nPg6MZMP9m6Yt78HjJDRrUM5LV705+Wy8aSYl2QZD984D0RgRF7V+X9EPrfdyW3pUYk3Vck4HNppERRONOt6hlgr+a/HZZmNFNINjOKa7GAaDjPdwhH+TdmGBTTxp9GWYjRKj72JBfwyrkkCFOF32p3B9mC2iq3OPJn/l1eI1e/WVEOW
#L8/fRJ8RO4e6hOvE/kPTN+99v9W8Z85A2drtMoRmvkQPXANH6a2+l9K1WAX18TpvDDFvVyeHtizoMRbzRYWq3gL/RD/zm4hkgGmDG8FbViMq4IfKmVrKmwH26Xz0WgC3l88/Y1meRpPSqCCkVpytvz8RYBXcIZB0FxhHP+UDh09wAWoHbMLh3u0+Jx+g0WzSmvCLaftJxN1HCaXKmAfHjEFwaRe+BF5acQZaHMtpymzHv8YkZ6QEc/6ZngW2yubdm9u/bFns8Awietg+cD8Zp77l1wJoHHPbtLyfBiEsizQy3QoPYufnq417ilWzyOYLdw0YtVh/rmOXDTPdQC9dptuXuLmH
#LB3ofD3RYpTvNy7XJ2o2AiRAcBCIGlZueohiE1mPePuhCmyT8ZE2Mkk9Kd3nPI21D/61X8JmkDdLXuLr011dSvjIrUjGQIKdhw0NUtV2iSmGglmHaTiXPo/diaSacv323jjqNHr9e3PcaYU7L0X9HEKfQx2ijokpKKvY7yUFdEbEEZ18dt/mkcHZ8ItyIhNzAumSQTx+osNiL8UlIc5OQ4pKnJwDxBfasKV8FkgvOPj+euSf/SMNZMUm4ji9LLJh8K7LOtgUG0PmrEV1MHWMRro/iQ0gEqvvv5ahNo+ftOpKT23Qdo8NjM4UDlQ/0i66j50o5QeC5ul0gPN81iNm3CVZ4Y8N
#yyKSoNROO/AI0+a1rSERyTam/gjoMZWgQ25XlrCnPWTnK9MOmVmhEebTIL08iLqaD6Tkzbvsa92PszMD8x8IJ6aE7OvS0cBEY0xVu4rsZbk0qEircJGM4DmcgMWlagzRI2TwGuW5ZgM0BL+GXOHDzGjw1GZn7EM0hdlz/A3DO6d7uiTot9oxpYaegnDNhw8AvUYxvnCvbvqbTRvuV/BDxJtcnAC8BB6700pvB2cw+3SAiqPoTKUSmEqjG06ED3C9nL1tNBTV+99h1zPMyqQgx20QaXUm1Y9zp3WoT50Muw+B+IKCAtKolMV49etjZ3rcBpkL+0fBRiyLVdfcvQDibbpMBpFQ
#itbsEZFCxca38/fquyJg4zEyKSz5sPPPVvx3EhfR3+UrYSFHNu9SKiKsEOKqt8yd2Vxb/gCywqy2HGj1w8DbUJRpmMTLsIpEqNtSwNrZk9D5CaISGDml8KrECiwbKkybdD7TS78d5c5jGS3A7yDkSJ/gXDjHNWVKc6qQcvN+l1P5Oa//BD7Cng3Vwjsz1jnFreEATxR3KzYufpnaIMuYS0i2VoBHA8VBCtAS+L7bgHTGS3xqXH1O4eM4W6G/FqFhhVdMerlIBaQCQXqmrVcRUWxYDC+WksOE39b8zQMCdEza+4uaZSz3pY1xQotdREviiP8lY2PrmjUFp6qvcNv23YySD1p3
#zPe4yV3JFD/3xWShdssMw1LkrclMhNckViPen8Qd6wkYBVtibW4YWdT+Evj5TUhdCxUqm9T7NbBs2Ii2G9URmBMP97uaYPWWTSTpeXonUcElciGEthj2ssyKh5uOPQyszObG5iLhEVQFjHUwRJiCbpbWOO7Oh6wF/u4eQx2nrwBBrXTPwFowiqpKR5W6SvsIyzAQa5d+g6V1MDqA6Or/3n5rf0o+QyWjkHh4TCedURp1fM36JaYbx4bjnZduOL7zrvl7Ll3CLbxJjxc9rWMMhuNVsL5lFFzVmxEA0i+Heg3R8oP9Wa4+zHof6mKp8pgoW5H34nr1/tM2K9TIwEvbreV4Kty5
#hU5mkrDKihJ+p5DBQqaUnEWKg4uYoCjAGZv7FHi+V3tB2hxyGHfr7ah4xBZ01V1ZEMlZ/yuH6SZKjtmVIDa1pNujloWDL4S/eHnAqAFT9dXMNSDZOYhHWFbiV7zukdawBbqfWGw0oZLO4gz+WymGyWugnyVjXTqzwR+zsa+tneGK1IH2nI+PUAg/yoE9FGysumemerBAYe6JaftZU7A1i5BHn+oDraab5ntW9I/IZfpL67RCe/dVva1VW1nqUDN8q2g4V1Q4/yZ0gJyimqzWRRM3vndf/v3cwmiSJQvAoi2VJ68Q0X8Dd6SE2cA1cGmIrjodelrxlfz3703w8q8nR4LlLQja
#dGD7KNH17mPfmsU1fb90ZbhZj7kmThr65t7ngzV5uV7l9Uip25OerTWjTMflqYfVPT2HEgYQG29SJAr+rz1a1cT7D7VDyformzRhkeVRF65DNdKFw/soWKzng1edM5KoAOJB17Z7e4x7TVJflAF0iMa5b0gfwow/bPnDpQERNJnVu1i5EYUviCMHH0bH+cYvbaj2bPsGSZRLmHcJ69cNea7ljunQ2cJvTu/ECdkMlq0zPI2sMBzOcgCzrsFosLI8rQbf30iqKWpdbmOdOmrWu2ibORMtVVuNAut/HRnXimsYxu01F1gbtgustjhxvlWv+PG4mcJ8y7D59XyHHJZFbcxyDNxp
#6sI5ybFM2nDsptK7OeDuH2/MuzCLrr17q8rW3rzaYfDWgKJxo6I3yleVWYcf7cOJGct5eswzBqBL+Eicq5WkH4Y9g2BUqvMyqF/sSsaoNyoKE4piTBlNJoOlUrH80fqOnpchgUT+LsAl32D6Y/K7wVzioD14FtLe46kGpoXzxNCQy47WykxjQADxmUWtR5s++pNLb1Ftl1f3IryYY+E5fn6aiR+9lQlUmGIQBx0NtVq9vAvEf6HArOq4iZZsu3/zu+KiBBIqc+DjZfSiINGvF9ZfgmR/PTtE8JiHeLeqSWT6nh3MJ955aKes1lm0nETl0YmVtlpYSrEmjncdkZ9IrKQPwzwT
#QK2KRqfbNta/KemxfFZm+SzXeZ4NS4u102YPDgEygfJ5xZ9JJGWp4U2LvLEy8IdJP4mYH7DmcFgUWJmyeZlxb9jvshKc4AQUA/JL9DkqNefTjqRWzfAvA0BUlXDH9CQ5GcJviyh/EpDapukU4L+br2G77cFPMajHkALTCEgB8TlOziZ3m7VM9mJ8AABlm68dVTaGUN1VSGZmwQqRWfSSQJmr1aqSnyMkgOs5kij4cC+cguplJNr1eipHq+UxB6jSL2esnlMsA2KAKWMHzBg09t+x1u9ByvAbq5Gzdn/FIXNxRz3x0dz48rceqP2Q/Lh6YkdzzL+sqVFcSVqPGj+iTpKr5pha
#wy21BWCkZXY3XTSxNsS5Vlkvivebb8XSrKX4fUZyr7W7Xr1+7Tzv/ODFQuTJl2J2x5A3nnixffDnvWzabFOTlaF3RQR1/rTzruC1beAlcEW7qZlAPPiBy//ntmR2l4jMAPJN8jXqB9CyaN9h+l9uDphSaStWmMSIm8mf9P78D8r+aOc/yR2LaYMMIOB+DlLPHVfyaZJkp3DqU+2PRspPKXQRFDFrxpMnYZvtSQiaV84STqNPqM26ZAC9ynTp/A4zRWjEso16TD1vjROPsNNM9+sQLhrQTqQQjL/oOo+uRG446JdCTxEQzQA39ngRHVrKzwIK3q96Oo3Twg/gdlXIGieMgI+U
#bmvf5yyCvdFs+6vgEA3f+dAds9/3O4Z0EsGMT0S0sY/s+g29obceOSjNeZEINxfhboyjmLF0RLbNqfX/jDJVcxPdzXtbC5IyY4AN9nuejwTd/UMhpBVx5RoPfFoQxeDvMYhnP0avBSNPhmIHSbBa2HsU1VelivAL0zRsxLx7QPQgbP/V30NmaMzi7u0/xeDGoqbcD9gcS0upO+QW4kj6suft49HBBg/GVQuAR6gtGzF6BvBK5X1ae1UvMN+UorZvp7A1SWOwM58M+XAq8RbSjFXWBEMLoXPDUQb8JcZEL9+Xm9OZxYm1uWo3Lv6XzAlyjTLsUNPWwqg9lk9uS0LYN6byfIwl
#sOkHybgItwp0aHuqE5W9MGKt3tlL/BojBv7nOZIGmJa5112sq5EXI+L5p1VSGzgzhYWK5okZnDPdTm7TAuOnZhL47XstsXcQcfAhvJe22HD7refQvBmbAOJ/dAIZLvtXpOs5AsIn8XASTFJZ1ACN6urkf7jI/ZwsiDQGLPOAe6HT6sNwxN/qhqcEr9PDp0NEMN+7iN/ayyjL0TzGbCJSJD41e6422NQ8lwgBeCtlL7JYqbrHBlM0zrLLRHamT1OeitLkpg+QH1EPfA9ec5JjcGkJwkJW33FyIX8VwKhCjJYmF/aY5lbaADzfhDm5z55jlwF7op9d/PMi0tyDCPcvUwqAyTuN
#VcgMPITazFF5hqKGzzYXYRPJAkmjSZhRj+ju6hg28Z+iCTdjUjql48rYx9isCfBzgPgTlKNCzLlUsKnOJ6hPqUEO8Ob8T7Hq/2iRolf5EJ0IDUfaJ6XrRM8c5u1E+Se4AnFMnWAteGQ1GXQS9yUS3+UarVL+IpU1AulGg0QkEuyZFmJDaD/vzySUxgHVMY/qCgt1kMak2z3PICM09HxLljU3lwAF/nf/WDsNId47vp8ToitZuB1a4fY+lZWSWY5YmfBtf94FyD/Y8SfvDE1+ThVMKw35QVRboPNtbRbtMPKYYjbPva+K3aQvzu1a8yuGabYZcU9K4nm+oSOlXctryiMtFewU
#LAr9JSv2qLvA18MMsPoVut7hAkPF3HBTBlgND4as5djisMKF6PyTOkA9EXDE+eIlw0yE2X/9bg7RDkOKD9dudNlnvf+YvXslKQh65M299ect4rBYCkMGE4J/wxkx1U+NuNiwFzbP2wryz+b+nGwP5xUsAnFCDxO97OkTIloe5erivBQzw8H/4QVszIQ4wYYQsqlxGtCRS+GD7hUVIcwXbTjVSPLHaEV+sYxC46fv6D+zSti0PUSp0ydoYKr5Mu4l3JcDgxb2FUTJCWR2b5RWPqayDn2kL7XQfN6zzWGzl1SnV0OGkWajjVwot4Pv93D5jR5MNXJQw56Rqn1/oQma/+iewmeO
#QOZLtD38kJJEn6ud3hUrY9ARaJFzHgYT7AeH3j8GX3pIXg4R0cXj8lqBxP27JOHnNXAeyAfseoVFeJxbMUuxeqbw09DoxORj4rOHSrnFHxAFw4PApvRHPGYLX8bRcdBotVItHMWz37tx0RQDqSHuycLctLZ4O3FCs5gMnhzHW4Fo+r5wcCk9wuMZTRWgHgMUgzafXa7SEBS/7313fCf5rEa2VdZMpGHdLmbNyX5Hwi5qv3Noy2YKZ4eNxTiswgcTKWYWWLsrBmDMWFlBn5EbHEVMupdaLMQIU2YEyf9JhXB1jbtjF7gwiFcrTCbXmc4u8XQNKkc0t0TFw0XVe1w4nNrnPsVI
#Fy4+RfyjasHP+ySQ86RsPIJjQy6tb2t//q2txoo22TzAvuf0KER4VObOxw37VvPFz7dMiWBrDOPiJuRN+hxtmzbBrn1EmGeXgVIN62NinYJNvXFpKnlpsgWsKgokkDtYIb4l/UxvmXuOdaed1FHpQPV2GZuFcHDBeaKs6wTgtU3nDPp8DROBawHqMCXc0NHQiraaZ+VvIeZXPMvPC+p5m1CZwi20wjqe3OMt0phftJVwmYAF0n+Id/VBRFkTEsJdnUHrAnd1uBB3X2vfmDzjjrUhxdhtfNlIY/wREGP/jqe+r1PC3S4K/4yDHHPaZc7/oXs3ANYR5Nc6keD7kqVbDXdlHQ4z
#x+aho+R2u4jLpt2SVRykC5bUDJuTX4I0n+MX/WktTLmgjPbd7vfYyGpS2cFsgIZEhGovC7NOkIduj4tKT7MPVokTStsekz3NQ31NSj+mmQTFeFXshl660TeYX3ylvANOFWy5HZoZpzzUp8W57nkseWcy6aUsI3RrOQSXcLWKRryWyQxO34OlzUVbDLqjA+uDluu7yuhSzB5TBlKErnmq14r9xlLDQlggcrIGbtYQ5w6vy0ooN8adYObKWjWGii9YCzerNWfPt/vJB30T2uiRvAYk2CZD0gAUtcu9qcq1l9LfcC5sYMvjaGn+d8VhYO9m485UwYJ0HpCdGS4xwj5X0YkUe3X1
#aIernkPegRnrYx+hTu/aui6ASmOe4oFLSfd304pPmfcHVbOR4Qqal+6m2/BXuzPTpuPqzCljgJVRYe/0VED0B90er760+G10otbYXP2fWX8zYBpGR1Ga8d6NhUhDnjHh1SIZSIZIaH3Vii2U/Vi1s3o+eb8SyBg5vNXrBc6YovHddYqCsOKTMhBGcZShP/ZVqqmhZzVXSRuOvWcWfEJdx3ncy8Rg3lV0QcMc36oVzFnPU+aRh0e+syJ8P+vzJnA25wnvCUhWVSA/Mrh3cC9niPU2LpNxiJfO48BtWylWJs3KkcYYR16thbNok7gC1vvpOoqaK1j42oWb+wrUd3ddlND+Hpz1
#3ozII/5pPYhfSSGZShGOlnyQ8+JZr5p+HMaAdEcf+C/VNtaHG1+ncet0q58HI5Tvh4j015R1b3Z56dwSn4J9S+cUmnb6zPz4idvJG3pwGgDrkqpEgclhWCchqJW8DnVdgCuIWtwrs/W8s/Fvr2G9NGEqfSfBzwlC3VIaoIlkRzcu8OC/mIJgKOItC0PUXjMQXdb8xHnU+cFL10T6lzUGovN0+pAJ/DNpcMDauQEb0VIE6aytReQRdPiqFLhF9CmLMnfPDA7yHK3ZgepSwGqmWCEq0zt6Bz3gOP1nYPp+dPwP4AIseS6F3ovpuPQ7+ONc7c3Q2hlCHXvGiDJMm1m2XoYlwV7x
#6rZFjn6GcUXk1ErPknKmCEdyi8pgB/c+eC4UdAPr0YWR6byeUjlc5umpfE3AgkqUSMoQrP7ysivvcQG8rCMhbXrxgAxPXhsGjzCrRlbM3TgYYfbTw06ZlGh+1lHO8TZeNh2CW4WS1lYrOfCb3L4vnh4l5o2/pRjo1vaUGyIHG2GkcC4Wl7g+Cvx1Smn1d10cW6IVw/QqjXkURnZVeRhODhGJQsGmheAyKbhWrYDNNoUK5dj0biTbglBv0a7VG2+XmhZf1pgs+pqQZOv9sXi2YSZaAeivHqoWVysngak6vimVd/Dq5gZstI/lm7f81cSL059Jq1EH54M4JsFieJtS3fynNzm8
#lDvioXCsRYrTje4b3FRKrUQgjEMSlWVqK6uE/i3hx3hvzyqn0n9sYY9l8NvySKQ2lry66L/QJp/Gopuhi/TySNJqr4bNinvxf8YOhxbKajYdkimeRIpGySYkdVbHwUKOpOU7KqPA6VWrn5dR2aa13ZWKVsTuDoE4zlf8yvNUSH4Z2R6yfkV/ZnSz4kYM3Y7U/PX1ButXwMKoDfxta+Fykqgvq4CA+fcHKPuVTOAp2lEBdDt/+jeOGmqrAgRCtOCUtwy7AhWE7ZAcVA+Xj7EBMEQIiTj2JqJ2BXrkQtkp0NF8l9xVrKCITudoQ4UyzIgwO+PTinxa+KgEvu7njyJ+/isfmyP5
#m6sTl313IR5JCk5HbLFoC4fVE0ltaNoiLm9qSDKAFBXNB0lduGTWKwNIFavLk8IlLQ0FB8/Z3CYvir90Y9sI9VbzLStbT6r5VoH5Uu1Wr7pu2pOzN3K/XayaOMlZ/kswbuIsCWsMYMamWRXKUzsGUcDy6MmwTu5Y+8iogG+q3062TS6Ajo40HzUD3hiMoWqxWtV81qTVTnabH16eKq03AYCqhxIz4WZytLJyrNAjX0ZcPUx1yrEXEokptlWHlBakyhNmPQ2lIKTg+bxbMcKajR+T/dcD7vN/yh+Rv+r/ZF1DnxAHFBFiredDfl/TH9u+VU0JYaa8AdzWbF9JqFFaA4e8jMD5
#UtCAWTB0UIUw5x7IrKZc3mIxgfkgBblw7+OvIpt3ZQ0vZLr5/yw9dvq3J84ijBoRc/b+vi202s1zC49dZRB8yKMv95FT7BvwmilJCHChYU01KCkOXvWjpwYMLY6Tu9Am3hDiBDKCNIG4r0ra5Uri0I6QdhVXGR9wCRSdbp1aA/jBZpCQv/JherSn0vdRvzj80JrTSi8Odmo2kMoAPXGJmKEb/QkcivzMUORr0AuORDNKfBmVcP3b5m61s3uCOi/p+6b6A1j0hMMWmf9JPb0k2myAm/jQr3dhDBVQOjw21As2oXiqZxBg2lnpYFk97u128WTxQ62WWVDycsJF6Hw6Bcq3LLp7
#OIF2DS7z0g5+YR8ZrUUHdoEntFgvtt4N6N1jfkf/ZsoJbzMo3ZarwN9vIyVgh1jj4teHKBu9ZPhCCj20WWNZedtGbRYnvxoiOhLgIcJJG+Zbm8keIddGYTFj1NmMeUSSSQKYXA44jYMfRDtwIm/8Jw4mmCQNGtJma2PCwIp4G1f5Uv+TBEjcvmmh5Iss1bFHzfFZ8A6e7ngKztD7bxYMRXafxpaz0rLp7ES1sI5Fx8tA4PgoZFOupZ4ZOJ7qaSHVwvNO7afVFxENT15xtAWdREleqacwVAYLE67GLVmHhwUfWuvNh/wLZDHGyuA1T+HChwxX1KuFZ9nyHcj/f3qNfqBrXrfn
#M/e1O/39M/oIXZrhJ5nTZfj+QzK/zZER98Scq/K3kJYyWs+1pxyKX8lfujntNn/6QuGvUh0q+dlpb/DBwOxEnQHcMchabCrFC/PLtuucqzc7HCmOvNnBUl2z6DhR4LRN1XYbPBYFRL/aREeyZPwCz+L0t7zvr3gpZUhVUcPiLS/BUsPqEDYAvvh4nwV6bHMDD6hKfrrobVw4dzsi8d9DyRGXZrRxmDtUpLdlXhXfGOvRfLKDK00ukOIxbKnIrWVDI8gwa0vh6gKYQshsZo+BIiEgvYr+pbD4JO6fm876TnH2rLfL6pKKPjHZdyeh4GXNrHh5W5EK+K0jH4tsI5f5bdWxSvls
#b0yB5WD8fZz1bb+Hv3gOJd7t3rKS4qFzN3yKUTecI4YAV8+iYL+4rPCs5XaRv1BWKda9QVRd2Jpg9R3g4bYJXbF6VYd/k/IEuBLGte9AYvXmcdyb/mZDdrt7/7lo3op0NcLGK7eru8PFMtQyPCG2ZppqeFkTQrNBudIzjAJHhgCwan/LSs2Exj464JeGl5raFO23mA+y1MNdACXx/RpnJy0y6Dcat/cLxE7B1cgAThWvFwBoEcz1k09R0hqbDnOCNHTCHhMGt8aqMzNHRAczvX7LaDop6+8Ipwqjd4Sb4P0euLINM+8oY+AG+NWnrjPibK5aKGJItVIsvWIKMoTM6vs+w4C0
#6NTUx6VkVgDSTF++LtHA9Bz7D7LNvJNQ+6o90uCMU1a/8u/bDDNtE5/A5spxDhRWpTpLhP5kedBtrwjcaXNwMoUaH+hX1wztPriNvV9zMHP+H+YMQRhbU9dV/WU6h3EvzbB1DzI3iSxP2FwrI7OsfYXoH7aqORt279Lt8mK2YKF6Eqtgh8iT+mIKzS/+tBEWWxOpuriZB1Di5GkFjUspo225+Tz/I8GeDCpuHV9/hRKTAMhUzC9bAjiTi6020UqV4EWTaqqW/9gHpuc61kmTfZpAMvVSfmGaD8p779aY121Q7JAnACSM4Wt6HwYrTmOo/pUkzc99qzo4H6lSTgYCQsyefMU6
#efwHnzAZmIGzlFYwhcl9etFb+ajmjXQYeCYhyBb+IT540Xc0VUMWOUhmxf8At/yKhCDQ6/VLTA5CzgT+DL+M6H6PL2SSyMjSbMtN7ovReLoT9ft0nTuDxr//jDkXHtsB6O1OzGrDy2Bo2oq3XzXK0H7Y3s2mJ8NzgBWn364+wJ6utNX2gLlwsrxsWBHV9hqzAZ1ymP/HwCDTLrRZGhb5e5k+O3dU5zXTuULQAzG+XoTiLm+PMjMAtt/O5XhZeeewUjDAF02W0aI+/PDoE5X9zO7Zv2y6AC4DtgoSYFFod2h1NpWrtOpymvKjeHMpBhILETuF3tRBGxt4ZXM+DVK8Pzt3pE7f
#KXONbpiBS9P+pQHhmDI3wtKDApfJJvKdJ0Fg6jn3YrlB+v4Lnmf9Yt9R16iQqBTbcGsKetevickBvno0YB/mP54kSyy9ZP0/fMdc5Pj6Jdh2rjTecupoBPQGj7H5+yNORx4CioOOQZnb99Ao6TrVHHqfFlpGst5ZvUqlZ5BvfhtpWbr442jrJHh91/6nCOhhqn5JqEH+ChXzzrThSHyv6inHz4c+Meo/Cr7MrHipu5RSUWe86kMxruxcVufckbTpfVQtFM3oL2LdFVJ6mbYW6f+VyqOOvZyqEamYueq3nE4wZbdV9x+mXiXs01XiK/bgXNlfVVtTM0VaI3g4Aoj2K+cnPj47
#p6pj4GZO6n+Mq0WFaCsy9dmsV/WhywM1SrRQsD6d+D40kE5xCdQCghZ/Fut1Ev2EzPKYIxCqfVev6HYC/l4MMOm8o99gZ89mgl676MeYUgXdOdC6A4ogHy6i6Ok2f2gT805B1Gq1n3ld4Ff1hhZ283XDLSVJcM4J4rVIRm8mTeGcBg0c2w0+R6410d9rdUzqNVqZ/oQ/mdZby5w6Ab8D4AZwcXAtmnB412OJ7yr6nx/+m4pdM5I9Y4aV8BXKzUcLylM0xQs80Wp1G2Pxwr5q8fRVrBF3j9zV4uCRrrmpvTk40+0opU/dQzkIVZ/77ucT+9cIigVU/zD+hz7TqUBHUeHKc7W4
#y73GuEVsdhwB6/kelr9V8NP0iwwTNpmh8iNpn59dZP3v4cqW1XT2ttV2MovTyjmRF3Q4yk5wEmjNk7JxLotRogu1IH/vS620VqNa43seNaVllMGaZPoiU/WqMCLj1ckuCf7xwTBoTC338HrASI0db2f215sUgmwj/5R/N0Okdcfr7+dMnKwW3mcuXEsmNRyKYeHq+F8AlAdr+PK7U6MJi3CVESvXCLPsTvdosWNRw8IsrCBhvSIjZKUwJIV5xPvzjvffZ5eqtY/lb0S4coYlEtZ45FSkFbuQKzsU0QqQ1dig7F5mu1PFaj8d2NAtTiwsZoSIpq81Y7EqhiVwuGWAtW0XU9gH
#+8awUBRkTrjVLVlirfgJxNrcUNk9MyxB7PP/FcGqOEVXelDAWjEpdGq1ekUamDAr4hWvnBB31Vx7nXnVBJtxvHewQ/nqRbwqcvvREbztduFgEdvvKppAflXM7d5FoxAT4SpY67zVCnhlAxocreSQHy8ilqypBsqDtLYTrtgz6MkgwAqpYBNo1XSdvWa2+ih4xLVj5GoTC28/lS9044iQpesAiCVgpWtfKdbxkahYmhMKUp3hYsKLm8KwOPcfNiyAVfRhhTC8QkB3x8p3qZ4gK6xIFjsJMRu55IN9cCx9wl05iCuqWKn3ecyc0FPCMY0NY8ruiAFdoz+VERKyXpaxQLICx7q6
#6PUHI3WyFrgiwVpY5/NIdE7kTgU2CBmIzR2YG+phiLVhDAsUaxs3CMpMBEcs9hMKZHVPSbHYodP0nkJEtDZ8ZJ1QluDT+85vELGsv3BDbsKBS+Fay4ROsdTrPr72fh3zw7Yq2V0nJZNhITQ76escP6SB8gCucppH6PoJmIL8kQ1YwBp986eyovpNqdF+9e3m/KjqHazkq+em9WE4g82+gnwl6pXAFe4bfCRLILsC3nBye6JXvFmkS7hqGb8CXN0v5PCE0HsHgXxox6FbFHjFKTIY0i6bcCWPpoItF64gtLtwlUR22Y5UWAZTxKhtvP17Da4O9ITuro53YJYkhVomVNX9TFLC
#MzWOlvEyF9r8TM09qFhJw6oo1s1bApbbRxmkWI5Wskiy6MLK9MoTQvc0JEfDyF5yUshqYTQ2uJLFUQ0hI3wlXNE9KjupWGwq5OQGOt6//tFtnfY1J6zrVxKqWBhgDQYFsHBVYBqbUFR3xntNCZ82FGrmZp91qWH53FGo7rYIVwio7sHtHvASOaGEAJaMmDHAMu+oqVpDKxPC604Ra3ckn9Hsjsnuv9LtDria0oolaUn7UkclK8XCDhrW6gemNOD4wYacpfMrThcVfkX5Cnh1X8ere/QODiNe+XSGhFdMB0GvvBHnr8SvSK+QDkY3wyiJ7X3nyS1JCgWvIF9xUp+sBFf2vYBY
#NXpFXzu0dq8M6kbzjRxNWeBW4FWEKoIVCJUevnTzCwn7A8Csvapc6Lq7JoW2wLCOrFConTlnc3ONXpSLCdmZEyc9Zg2L/Irx9pcsYuWxo0wJgVrgV3KAYNGFFTSsASErOhtiwNOAdLDwKz4kWElzf31KmFp0mBSGSymoYxWK9Y+Lo19bnb7khFHAwpX1JmFRnYYPq64icWRD5FgN+a8w2R2ABWdDw6xYW7lOeCoP7KNBxfqSh7snEUtzQnhHdU4yxo4qXGlSKOCo/2+NYbv6nV73garuFLFqLdBCy4qzIRKIXvdobijle7WGXsk7wtj3V/iwyK9UcCdeAWuIV2E2g+IVAGsJ
#N8MwyO3Aq8yvMFtU3VemXvl1zt05p895Pw5n9fldE1m+4rgg61lwuBLAGty6+apM6yNL0w2zKGchU77C9RLDgcMVRvPRJWpwxU7Bpq2PsoBWXKRW8cSq/uG2vGX90BELoKV4JQeEd6VYilc6FOtMXQ1lVoOuOA8rW0ehYZFhQW9PkGWbAxt497Og1YluotUpL5/oP7mMEJtglUxYfAhWrBUCrBS8xiBYzrGmAK0OJSzi1WvRihQrVwpBsbKOdXm++2FXKdZ15FdoyI+AdUDRPVTqZKWMUDQkzvGLY7HadLv3vDvntFAsFgrJsNxNsW5oAylW48TrhKq72xQ/o1hXlYilFGx7
#q6c5IeuEBa98yMylwtWkZh2F7H7xTRnW6pF4pDs25pBRrV6ZDoZ8kG00QCw5vt3YbIYx8Ir8yqqDNIuCXjleOewlvFK4grd99wBw9fHQskHSK68ORvlq6vJV4lc99zJItK21qtPp3aodQsEKXgbWB+G+8uFXhKuoXsWBVwArOVsCV45WdDDkNFCC8CQ7oBU3PqSMheTQRSzt05EzqFiCV4JYSrFwb45RLGFYcI0iK6RplAzLfO5udDe4SpD19peW4lWa1wBLAweOcnpfbnzWlSxYACpoWPBirZ3fNw4ZIV5CO6F80EqABcj6eYqVhvlRxzqk5X1wsbe99WFXKNZ4WilYCEhY
#7mpAlbCVMYNd0Jv6OMFCf867Rr2hUGiXORuGaV4Sh7t7tKIbi7J7oliKV7LV5vW+VUQsgSz9AM718ZMxyTuNtmFYZXaXAGKVhkLBKwLWCCRCVSxA1EP2uevn2TP6+iBe1aBGTrOLejqIq3EWpFdaHZReHOJVkNu/R73dyoNIB4/L2KutD+pl6N0RPktwuAKwRiPJV0wHIbazaGL8qjadQTfwyi6NVMjiSGqOFq0XBym2e2mww9kxJFdFZ/8IqErKFQFqzbLtx87faXs3KQs54WfDLMErTQqhYl2ID+tGQAu+hrmqnAGueJEqYlms7n/c/PFLXbz6f+6hEd7XBRiaAAAAAElF
#TkSuQmCCUEsDBBQAAAAIAAAAnF1tL7YExAAAAEkBAAAiAAAAQXNzZXRzL1N0YXJ0L1doYXQgaXMgdGhpcyBmaWxlLnR4dF2PUWrEMAxE//cUc4ASSM9QeoKF/q4cK43AlYLl7JLbV062hfbHAmvmzei6MG7eqLbXIYneMEthiGNzzkg7PkSzPRzjiGZwujNaeGhdHVb7hLctefxSA1XGKqrhDXUXHmx8sW4DLpfrEuifCEIkUt1P60Sq1pAYTC5lB2dpnAe8R0zrvhoL095oHN84FQuX6FS2zB125+oSe5tP+RN+pB0JCznUzurPkr1yKS/9sYfo5194nDAVpvrvkF9zB83R
#brdt+AZQSwMEFAAAAAgAAACcXcezFpjRAwAAzAMAABcAAABBc3NldHMvU3RhcnQvc3RhcnQyLmJpbgHMAzP84nrhSwH8TRucAIEL3m5RhU5aX0cAW7FJilySr5CE+V6aoBj7A+HZAaADAABc9u55LN8F4borYyXEGl8Q5+RZ+qERszeqUhhZXDvcjTF6rgdprauITLqPgMVMbSZbRsLN/O5uMjSLEr6nWYIwsMJkZMnZyZrhR3PugUhUKOYDqwySCY6/CPkL/Ooz/5j2R2hwWRGqc7ZsJxDFM1DWofjUiGjDUny+Y8UjowknQVaPYao0PC4bygKEbeZqCqRvSgPalSc53OFq
#Ch2FHydzl09fChaos385QvF40EDEgSO8U9/dntAeNULwuuZBi7BkWSIOmWN1l4e+TZbtSJXwn+EINAJhRHyCSNeku21dsw+cMoLorMKnRmhJMLvE+CCdgNKIaPo/Krizva1+bMsI8bSkV/CxaCTLXodb/NuBYCsIHY1sTvbwSBRNMPvccw43RJCUKZRkBLkCVfW24ANbLfHXofHDMLxxFNUpBPSgzGHnueHknECcf6J4HCFBqzvSH1TjQ3S6J8tq2yaQ+jFNkxGRMushdXNNiTNjDFYMJNvgRL2lu63NPE+Cxy+IKC1NdKLweFdOGZr2mvKAw7t/fxmCTieUgLkegDomZbHL
#6anjy4SkjSCnfTBUNtxc0X3VJiha4wq/ArRrTtVnzcUcX+CI4BNTicx+X2eXugI+EHKjgaQS7fXHqQGEUMUeHMCXlgWUZ5kE3LFTjVifyVIGqYNDuqt7T9l7DWByiuRariySa7tiN1gA2ALKYlRsjsQL7xpxHnT1hi/9b+UuyC46cYQaDUcKDc4BGReJP2gDIyZfudLpgUPc7YfH9doiMcWimSylbKFtsI3Mfo0HONxet5XjzjDoziduYk2dFoFfz19uaRcOHtASKzaGdtk6RC+Tm4BbU/7PlbvHEKJZ720AxOQkzU9U8RWAHHsPUVfWzYoQc2dN8OQ/JlUAqe8+PI05ST4m
#3LoUpBKB+oU0H84aet5etGpIi4CthvazGencFObWJWNRzxk9BXIX2YoAdXB8b7JFwlxVdhgzZK0zkkrzSSmX9iJcNoi6Tp+RtnljzLTAv6xh8gwytIW5F2e5sVh7aiqo4sji0aE+ToqyNPV7eE9Idi2ZNeEbnJ9LX127uOl5jB280hs0caXLUrYiR15+Y31wtlD8JVeTDxDDac6v+e3C4VX+28mg9bYQ7NGYXZc7yZANC/nWTn+/hkTZUvR0gi+PUz4o/DSdKzbvVCAlqdjArcKkWW4r/WKUSLskoOKRPxdNLPVBl2S6blje4LvBzulpeHWubXWfCW4ILuOIUEsDBBQAAAAI
#AAAAnF3W04B1HwoAAD10AAAQAAAAQ29uZmlnL0FwcHMuanNvbtWd3XLiOBaA7/spXFztVqVd6aSTTvYOjA30APFg8jPTPRfCPoAKW3JJchJ2ap5sL+aR5hVWMiQxiQH3ZAInF91xGzn6OJaOzp/Uf/3vz98/WFbtCoSknNX+Y9WO7MPagblXT1Opb3zT15b1e/734m4nMu2cmKbhlCSp/XiVP5e3CiCGUEHUmDdhTLJY6SeUyOCxwQBCniTAIqKW/Uoyhlrh84TfktjLWPjQIL8FHzXAvf5Ty1v+cbCGrkdDwSUfK/u42choHIFASXfy+fz87JNz7J14nw5REjYom3iUERYC
#Xj7OozqLmoKyGVrINpBYTTWmRxUDKdGC9uEOL1yQcqHw4g0FYTImiuNUN0vEW4jR4l0DUVNM2vpb7cY/d276Ld//ev7l5qZ2UER2eEpjrszN+sD//r1Hwill8P37zdmp/tdDO+uh3W+7+F4PnVWV+zVlEb+Tdr3TzkaYJP+E6Ds9wsjEDIwi+ePV0+c7kfCPjuwWKKmI0DB4xFsUo16PyETPPpx0D1fHzSsKd5iUQxnlV54JRnBq2Meri/GYhoBqupdOa65fd6PjcbHUUbhxAx5TRagAh8eGzvxa3MCKhrN5nyvAKtl7iAbacqZqbvva9EM6r/qg7riYBSlANASpUEIu5rx9
#wcC8cMyIwR2Z4+RjemozpnFQ4vnaA9arJE42o8rrmeIJUdAEOVMcZ8QomM1TMA9ghBvyiONU1Q9ORBNu2zzBqV6WjPWYiAS1FD29joxIOMNqoC0xeyRFLcaAZywyvQqsAeCbEb/Hqmt+zRhc0Qg4RjqHi5SLvJdO58mg9UhCY5S2wyrwz5k2vOtSUpy24hAILgUZYCOqO60eRJT4MZmj0i11/VgqeKDf4h0R0O06mOAiPoJgLhUkssPC5ZSAyM4/cATofm/BiXkWufep2JomGZNYbqLnqbkqOo1v+w38KVdcTnlaiX63ok/IfzmzdSf24hIdW77WGB8mwbbsfFveMLdkOiWx
#OqtTMeKCPfVR8tm1X1t+iCgobVywSLtfwQxUOG1wjill6hCQRMgg5kp6AsAhkjJEA6HmXFz81Om3PPfKHWDCmo9AdCmb5WtSkFEFrpTAFNUKEhFnk0oG8x6Z0PAnyiYRR7WmL+js4y9nJ8eec3TUOHJcTHiC3I04EZHf9DBhZTzW75J/7AIRrEvYJCMTkGMuzAxGBOrVHbeh56/9cIGJjYjkisYxHDnaZ1Vi7sqQpKikF9M0H314mArLcptGETCHqnlxQX662zMWm5jzcTAleR4J38LcvuxeamvdNj/97mWAR8412tZTWw1IRBGtxYW375EQRtqSsTtMKjIRJCmOgpefNkAR
#hCNgptVobqA3stEohmuqDbTjgEwIHqE/MTqERXNHZHL6Dgh5RJBRGmMNog4bo0xtExFO+dhNUipQZYY/N71z99A7MwnXcUzvEaH1fxk6gkt5xzEtkTWTsSSx+f2YglS+nppckNxb6bAQE5mJ4CgiFQ1NEYe2ZDHB0VDWhfqYQwYqQ7Ue13weEyFyNjeiiot6SCJIaGj+haoUpmA6jDUzTEgCspWM2vaAz0k8gFseq6IJsb7VEUI7IqB6WtldegvXJI5T7UdgmvuB8RaHV5iIUq7oeF5v2MurXiYpJqXUmOvezRYMX4HdVZE9pLMhqsDdMGPQYcg8hNrJ8afzoy8ndft6SpTU
#tyvVnew+qaAtwF9pesn0jBUSaYlbvvsCjGGITHrFMnE3Muu1VbvxPW/48+Hxl6/XvXawpSZ8G3HGqso0776qQFsk0SKtb0v+7340rpSttyF+JWB18f0oXu/49MThSUqY/j3oMoUFzsAnlG1J9O8TUDsJTaGVz+4IH3usjJipmPNZ1UrwfUoT+cv2gafxK1/1Tmpkli9aT3K8wjSPVSxn3SdmEAoAtkj5IqY0W6Tce+2uUNDGrkS9NgaZGJMKW2j2yXg9pQoqJG32yrisG16UzqDndEgcZhV2+KJATUBsiXnvE/NugWm6zBgN8z4lSbeVFO9pbXqQqtk7kxL8EyrQQ/SVq/zb
#We5LxiEI7QNtc3j3h2mqs+2hc9nBDKj9SLi4BRFv2zO1z0G5BNUO77tA7USmdkrNfcFv6da9A/t9/2bTYTgd8iHcq39EuG+H+wvPTH6A7dDR/FFEs+mhQvh3j4gPBlOebWzCLd12Mg8G1lhb9Frtw+jJvEcLrVenaAJK+trMG3ORDDKtC7btaNtDJXrzyPt0dvzFvui5fUd3R1jkaCm/Vlu9AWkIYrVWXt9wiIAF7pZKp93zNs5dx22eenY9uAx8Z7FNh+CL6TxytmK9SG0phtg9XlDvBZf9ltt1neHgot9xAoeb5FVAEpmxSb4FKpiS11qp/zz4+eej017HGVx8DIb1Qac/
#dAf9+rBz0bd7QQfnFCuR9YXdHTZt32mROAaBzuDaMjq8OHtvA7rCMRp71BGLEKBPoh6R72kAL4VbpdoFIXUu9MUO5K3HKyHCb9D70XvQGCvCvoY43HryACbshAg1nOpxIZHmtNYpvJ4Gog5nSvBXxm52qKR13yxaTMh3wLxcvd3+pY+Ndr151NCOsznbFKeNVOqGDGCijftFzhEbsHv4+fT89PPhQlPo20DE9oN4d8/ZbbkGQ3BGQ2l3Wz19Yco/8aXvHn3mtl/vPIUikI7XJ9jloVMQoQxNlYHm6bzUnPkE0WgeMJKOqUSXey6QL3P4QZaaI4YvFY2povjs+QKxS+TciYGg
#01sFRo/GUOXQzr1Cfs2SNK89wPy2fadNRGSO9GhSMmHc7FDAajcWsY0KeDy7Fy+mOTkPBFKbdhX0loTzAJQyjgNi0jy+1xT4yqKeMw55hq8qqgCJ2UQtYC5XTrTR8hVUAcGUQhzVX5naf1vM/JihfI9ogv3tIw2+FAm5mGlKvMo9mbfR+foLF/TYs7vA+C1/rLbHxlnEm3dpQo1/v7h5pXWRtj4CEBhT5U09IjsstM3PFQ2qJ73voFvfi7hNOqGKxPrS7FtCFy4uovb4SDsilY5ufjvQD8tNojVfgARV8r9r9YnWoPpxU9ZjTfJyKYusFETm3+7pyfzepi1FVpVqsbJGhUqt
#ZavfSsX9gHzh9iy5PHPQ+peJrB1YJn1+YBn5H1ht/8BazEf9s3Vg9YLOgbUM3P978/f7oSj0hvalEeDy9mXRV+tvRD6tH4k6WhUifptwyzNlVZ5Yk6Xa9OhqhqhCJ88NhI2PrM+MbHxfL3Ldm0ZDSZ55e/PVHK9VIb9qra/T2N5dSY3ExmH4sj7BqlQotG6clhXpWBUKZCyrYqh1teGaMOeaRltCjKtPbQvvrbZ+GVpb/bwkrLXaoCSktNqgUjjn2SNloZRnTcrDGC8alYYQVlu9dN9LPl91nVcbrNNxVVzG581K3LVnTda6StZGN8Xa7CJY68xzq4JpbP0ds9SqlE6xqhuO
#VjWjzdpkMK1aAMaO+fDHh/8DUEsDBBQAAAAIAAAAnF0O/aJV/AAAAFoFAAAbAAAAQ29uZmlnL0RlZmF1bHRTZXR0aW5ncy5qc29utZNNT8MwDIbv/RVTzxMCceNWCgg0GGiZxgFxSBOrzZbFk+NSpmn/nbRMvbKD8clynEevvw7ZJFm+AooOQ34zya8uLvPpb1QBswt1TOGPIdLbYfSGnLneQv+tJNAMC4iMBG/oAp8oY+ZK+7ZPZWphfDlO/wLfuagrD0vwsAWmvSxWtXWdNKfaoyz43tZQWGHoM5pNNAQQlm4nzL5Nkxbubb8KCjSZ5t/aXOLOeRTetQUY7b0ss3hSX6Zo
#GRVrEtb77tKysVRnH52FstFSGlWD3SxgFx5cuopvKWyv8tq+VmswYpWf2vmCFiikOQVb7efAHdLm7OMYvM/smP0AUEsDBBQAAAAIAAAAnF3WoB7x1Q8AAE2RAAAUAAAAQ29uZmlnL0ZlYXR1cmVzLmpzb27tXVtz27gZfc+v0KQz+5R4fInjePsky3aijeWolh2nU+9gIBK2UFOAyottdWf/ewEQpEiRIEAKULwzfdl1RHznwzkfiDvAP970em+/ozDClLz9tfd2f2f37Tv+2wDG6IGGGEXs53+xX3q9P8R/V8+WQ5+bjEP8BL1l34+EpUhxCeeo8Kz3S6/0eOil3n7528vZ
#0f7Z39+KB3++a3IzWUYxmlddrP9ewEZHR7tm2DEM4xEiyQTB0JvVOOEJejwFo7KeqOjx071n5LE/rDop/lZicfzBCPMWE58+RzcLn/1chZePe+vPS9k/PjRydQ2jxykMq04qD0pEDqdG6Cchyycrk1X46pNSUToyE+ocB+jsZRHQENVQ4E971cdFIt6hWbn6ipZTCkN/RJOoJiLZY1am1lKUWH00i0l/sWAFExKvxlPds7Jye0Y+PsM5Jg9V/PXfS9jngzbF9xzBOAlRTfCzAlxNUYzNvQ+N3I2SIMYxK661hOqflmgNzArbt3hWV8rWfi4h7x1kyOy/v4vq+AZ/DmmyqKmM
#xe+pq8tkfkG9xxVqlpPmwsYqaVbRxzzVQf7jdxgkhbq/6FI8l0EY+uU04tkZgdMAZbkpPPs9//vPd+1hT3Gkx31T/GU9MgWtTlH0GNPFZEHjAD/M4nrR6t6bglwfLMpVyZA13b5gv4IuypvtyBhSMA1R2s6KnNYGp9LWFCKzbyUykxl9TnNxQl+up/YEWwFfwCkK3EBz5Wwi83KUIitRTUMrqteRcWA3ieFoJOFG1Ef9ILCnRwl5BDHpezF+Qo4cNIKb6j6g8ykm6CSJY0qiLagvHUrMfvAMl5E9gcrotzNEzhObES7jX6In1mRbCcBotPUQ5IXJURByfGdhyD1YCUTAajIx
#rKsPQeOIb6NwrBzbEyjHZBXcjRggbaZONvxhHS0YY1U9rRgpFZrhPTsdJOnimn6hc4v16wr3eoaj8cAF8il9JgGFvsUXbgX+jaDTcPNWQWBcoDhG4ZhGeKOA24k478QUchVdwMji67KOfo5D2/CXKH6m4aNDL6JXX4DftLPNMn0Np9GQ9IOY/VFfAOqHxcX471qJPydXyo3V4By4gz50B72/a4BtHG7ZWLABbvQdo+ctN4JywFjMhUWxCqg5Gyfon0Psu0G+wMq6ohziN9kMUT4rVpkhyn3ykF6hOX1CQvC6kBPWcct/v0IPLBvh8itSProhPq15zPCD5XlCvFiuK6Ru3/O+
#yQQFyIuRX87DCJPVMkQJawRfyk9qy3aJpGt6VjObSpPOoLrOeCH6xeLHCHkhjeh9vJPn4+27usc/pvSFJUHfWA88gMvGRAwnS5aVWZcKfhn/LPX6p/vne58OjnZYFoase4RCjIiHBojEhW5SOeFvyXwhXvhIkWA8+AJD/xmG6BTDB0KjGHuRnAJXmdBnFI4ggQ9Kt3JBbsL6DCw8KqBJslhQVhdFEZMDkliZLESTGUaBX1i6WksiVueG5J6G8/JIopzuHwn2WG+JLhTPb1ln6haxQWXd4/nyy1hhl01JpoRuYhyw7i1S8Ra5uKZJoZkrJziD0ZIPtlQ0BpQQUbmNkgh7ikS8
#F83bXGWQZDFs0otp4fGxkCYb4xll7HmxQP50OSFwcY8jFTlWNniBZcZxSAPH7+wgZP9CVyiK2VhiTDGpH4e/xgpbdl6uWTs2R8xnfd9JsfRdOzguE8scgNzDTogK3e0qV7mEoDKotMbSwfs8/cSbIT8JkM9nWAq55S6KhqkfvZ0LvU/RPSI+6z/A+YJ1HZPpHEeRcqiql39fJ3/mEKQewcqlaTxMEVzINUkeHtjbhZWTjHqFDnUKyeYIFHyZSqM1daHJJY3xPU6ntBSqrG8nafO+luBNhWgwciFBNqM3QeET9lDnsnGgEyNzBDJPpoJoDF2Ics4K42h5iri7roJ80AnCnYDR
#EqRuTNVosnJUPh4jL0SIXGNFb9pAjI8GpUO6AdxPi7KhNrMqh2JRvlaPul0Ca7zzBkHggRxQR9x5L8Yaw1Wr2ZKioTZWySu3RHRlzwGrDADH1PLnk3tGti7if+Y/oNJbXCRe3W5X2xyOQxSheLXtSQyPi/tCf9cVGp4LwFKCPqvtOvQmzOxd6HcCvceHkCbEV84+VPoUChFWUIBjmXJvNHNBeUAXOKCqmmKo5SntTfkpktdPxfwYHw9+XH4ej387Pvrxo356aj3/fIR0Nb67G0Fvhgm6u/vx6SP7V5a+l6WvDIhXmTinYb7y+msvDhNUH4H9/Y/7exZCcIU8WJgMaRuB/hCk
#CKYxUBg44dYfTp68fhLThtV5M46yAwk4GBBoLfjqjJ1wP/1+VU94fYOtqvH9fmXc3K4ndVFV8KniExgOCWMSNuwkMKTH4Vh9F4ICoClfva3d+a1N9pdYXHgR+XifH3BwVX5rdqD8VNpXaBFAD62IF2toRxpIn+qgu1pcm6B4RfQazVk2igc83LFsjPVW2W4hvMU1a9YY0vmcz+35G5fzvHYTNqAAbVq1aQzdyZAt3VuWgMG26gE3WZXJf9zf3bVFfjyjBF1gojhv0YW+gAQck7VS7XosWlO7pUDsBedO+CtXt7zXWQsxkk4jyrFBAdxsJG1i66RUnJS6MMb860fPrIerHTVz
#h2x4FMaQQBF1gWw8bjSy1u0X4CiSkYXxka21D76omOZKuwzSrZpi+FKwLtMVZvbKZTsdPcWqnc7MXTtxi6Z8wXvfdkOR4bZrKFRW/0kwexWv0JSywX7zKH7XTjMid2EcfDxUTsEp5tpVskhEwCD5fJixMI12Tsl/KW5jKFFfOyKpo8yBWvOtGjkhK2ZZh/U0GydZ9ws/dm0m0snRIch2CLabVFXZdagtmmcVZyGLRSeRPlgQKXXfRSadpZNqdQwxiVViGcyOCfsubDWGTshe0hgtoL8BXYnQhbDW1C5lue4Iw0d+6G/j9UaGAziQ8QKrWHqqWtSu+1jexPmEwphvPkMva1NV
#hvsztBt6xPBgxLte3xai7wOkO8D9Ge9c2dtjHYmlWJlQWTtpRMSx/b7noQA1zaUaHfTX7mU5IzNewIDYmseGUqxm9XCbvU/GAMbdLmuDA+w9crqKHpeRfvqyJrwA7oaXuzD2EuOxvImteWf1495mpa98m4PRS5lR0x0RGcN4Jsb8X8/+CQY3V1dnl9fgZnJ2dXcnd6H2xpCg4O4uC0ph0a63ukxjSHCMYZAlGhKfb6iixUNRqgMZpSxw15O7u53Ts/P+zcW1g1zUjJGtTYzKYZ6MVD8Wo51k8TPftf+XmldfarJJhddUbNLNoXy7+kI5p6Y/iqirolMvIHPTbueq0mzrzRnL
#R3pQo6NO+qaMeQCpC+MWTGXiZiqBebuAS5rEiiZdq4F2N6sgJH20EqHWxq4KlcOyLTSom3znWHxCmKHxv7tvUdyYWfWwbndqovN/8MrIHdokd/jKyK0dWN6Q3f7uK6KXX6WCH8gFuldUvU0XVClbJ4EJpCng4Nr6pmySHjt0XeHkF0GZMa9d5EvXP2Raw8W91OaEvrgkWLlDqxPJYobNNwJvm2F2AZkVimL/rUB8nWTTa9w2plrJ71Yrn7S9jx6flPc2NFU8yq6ObPtT3HZvZbOVkz7fLfYfkKq/18RfdU5nsz1JMV28T7M0DqmHogiVFut0q+hizLU6OR6pzt/LU3M7g4Cl
#i3du0XRlVGuwI3UaBzDmeyGuEhLj1R1KLdfqM+1niHAJMPKdjnB4iRzMYIfWVXtykcMal/F8oUdlY8haLA6Yj2piGsIH1tCSSLEOYHiuQAIBgdRmi4LCyM0YLp11OEXFWyW6sRVAQCC12hhQb+Tq0E1lmsV4uVM7WBULtxLfoPMYsBpcbeLkvCWMqtNMHWLNcYyJZgcqlTaujlNOxIHFjYhyGJDitDkqWWvi5BQUjgPmD4X8tMQZ8cLlomE3oOFxqAwzPYKxQjXf4GYE4GitzkchYcWM+NOlvAxOvT3QTJAUE0hQsEI1FcQQwK4gqe8zIq6IaN+SK08S58uMvmiTtRqsFjbr
#DNYX8Q8sLOLzSwvTW3tZd021CNLE/UjDnTsAqQcgXBiLoLG0WwJq7wDuNAaTSPlUR4r1E4diirt1NyKXg70aeusX+1qJHUcDHE5baE2i7jasdpivAtuee3OhcBn19LJlKyEXUH+BcFugvIpXO9LbjHPlZvxOjEso/BDOT6yvVDfyWyDG0WSLqQ2mRhKXUbTG9zVSXbsHvJal4orqNa4XMCHeDPDEIEsMrqnRHnJ3V7JU7iN3wJAjg/FAG1hzhRxJsLo43YEKOfjr1yG/492BDBn2a1WBLy58JSxW6RfbFBPB+lvplVtcxOoFA0YkEvuBz2kIhMOU6vVyYbBRXCyctAKxLhLL
#gs+6qDTwVaexDVRSzisKlVIXQPowE6XJxv59TskiwO1fFZPxtiDjc3yPAYKQr5WIcbTP3UXgPqRzQOATfkhvrltA1pWj9+X3xWwprcEL64C082Fd4tbNrsn9eGlJ4UdohIzt5BJ2TBgDAaysu36GQYBUV77qRVCuSwkRJHgXHTLTLUmRXYEbQhItYIiIp5CkxcVxRTDTGU21TW3t72Lqu0/wvOlC0RYKrKCM7ylSWChq9W3vTU0/Nduf9Mf12qg+SavQJ00GOJ6pQEoTq3THIRvkk1jSTWIqJd6EtMRM1y5SPMO1PKWFk/sjedsUplwUb0DLKKeIMnLGb0Kz1bYL/ikKeHaW
#/JzZHP+34bRWW3EkMCgiG2ukN3YjBr9IjZdKVhdmIy9LaqyuaGPY+bDOXBATe6uasMGBh9LNNnzNvVYGVzcnyY+wcL8iG/cs9dIRT96hYcNLf5P+uHLtT/SWMnQ5vDDrJzUaWRfgwP82/TfyVNvU9Ap8alTg4BRI/FYaaMxMNzPtHR8fm8lQ/hhGSwmOGyUQ0K3Yqy3sEu/7vhz3dprOq/+m2poEzIe49ko6AjfiYwOmU3xpdWAKYH8sNSRekPD/XeBpCLsPqva0J5ikJz46ClJf6RjLkwe45y2Of9dgsT/VSPZfp8+s/uLHwCNWsjprpt1Exr0AKNwA1jx2kcoYwr5Gkxkb
#FHYWR3uXv4DvXoZS8y0Wm2zfoWTNxha8m6PckGQgkXaHbT5NvHJmfHWAztTuAfdsD1sIn9AJ86cYtzXuydTKIdCBgDfev6YycfChA9nxnvCdYfSluXOef2nQRR9VHmJX5Wf9arPs9LIqfatbvT58OrCnZDKNxLY+1tO+wCR5RZqqc6ZTV225zdvT6j/f26Yiq1vfEIhAQgKBadahLBvynXWOF3sqH0a2S73KYJtr4I0fT96UqAT+i8S68oXnDein3ycp5v4VEq79cG8t6TZXRua3A3NYkKFssEtp0+tiK18QtkyRY+qja6CKO9ri88aWaXPMn0T7Df8c859v/gdQSwMEFAAA
#AAgAAACcXfWn47HDHAAAKWkAACAAAABDb25maWcvTGFuZ3VhZ2VzL2RlLURFL0FwcHMuanNvbtVczY4bOZK+z1Nw+7DwYJTable7u+0+qfRTpXH9aCvLdk/fKCUlcZVJCszMKlctBpjDPsZg5+JnmMsa2EO9ybzAvsJGBJk/KieZch8WWMwALVcGk5Fk/HzxQ/7Pf/33v/+OsW/GqdyvtjzbD+tf37xh+AgezowUKkkfrngm4K/fXMqV0bleF6whHljSichXRu4LqRVSvpeJ0DkTJi9EmgrFSpWwpeBmKWQh1IA9lvlqqwSQKZbreynYO1UIU8DTlIhHZSI120r1WK6fPm+E
#+gYm+jPO1rAxPJmcljJNhPHzfDJhFU03q1Op1ny1FexkEl3qBNiVwpRqk+MM99wI9kJItRH0JcXvu9h49f3r1z99Nz6ZvZp9962flbE2BVfcw0e8N8AGz3MJM6mCtRbbjuvn4xSez6TiaiX8XBDBI6xnNxuj/Z7Bghtm6RTwZORqW7g9vORmVyyFXsLfC1gldqdVw6qXKa2TkUomRqpdQLziK/ZWw1Yo9s/sTKgyzz1M3ohHsS8EcXTV4tDgH8osZ9M8h38etWDngqfFFribyUIJmDLI35nIYY4tSDHwWI3oZrIhzSPi1JEXsM87mNjJfZv/oxi+EvcBJluv8/C1AK3Uiqcy
#B0EvDhhYC5HkxOtUpplIE9jhbs1DRuI9CGbPehGNV+Lh2XMBi/dSpHnx9EklR2gesnFruMpTXuiAFWiUqUXdzdXTX5ewQKJ4RBsQoTociLhVjg9SJfo+P5rBO5GG1+lGyNy7Y/Rwn3KFCoeLZKm/VnA+CF5sQ7bygygKr520D++0gVfkfCO+XJpm3l8Wr8e/XJ0tFn98/eMvvxzlUPReptonKW/n0ag2jI9lxk4FV8U9iA98O/IwM8BR5UmQYFp7Hnx8Kz5W8nVKvqBTpt2mDkfz83IZMuPE6h/YaM6Q0MvyrFQ7/KebGdYrt9JTv2ExBh+pikSsdt1qthhfguXfhDatWcPF
#mFXUHoV7gEXJQLxBWuSG5Js4uwaKzHm9QuuUdb2TvcB/w/5LlRecvGS3qJ2JAghgaxI/07cSFsPDJT2zK6ZSsJ5kg2BTK6Vrr+uLO2HAfItuTi7B2vINSL6fkZFaSgFynUmQbplae+dZvcsYuZhwlEJu5Lra16URgGVQN3m5ZpleynQNLK6fPm0lsk67nO3XHF/+M9vB6reN7h3qk0o6P6D6dTJ5L8V9GOdEjsTj18HnAzd7ozeGZ5kVxBryHGFq619/1KUB9+FnpSLoZuQcvjXHj18XqUTcdaUL+VhZ/518xN+wHQwYEhlL5EaCuMHf4gKGNJAyyOP1ei1XIqjGjYyf/PCq
#3/6Mt7wYsLnagrjljgnY8gHJg8xL/BL8gl/LDXzamkThYAq0l3mQ6YWG7Tudz7Rxku5nnkjZ6dxnq52m1GAOYfZpmUvEH9EINuehkKs8msBbc1By97avEIJYp7At0oixhs1YuYk93NbEgJnGPC95ys7gkc8AxCCfaYUtaezTJxO9RZOicoQHPZsPgrLaPYBYicAKvi3No7KS52ED/rkr9N4RPYtlwCA+fSrE02ewphuwp2AMEpY/KBBsrQhZ+Zj8KJIbgJyyeBguENiHgAESM0cdOWoPqKOHh+DkcDjg3ARgTd5jM68E+tVdvAcoeAuiEECalpIRKSNaz0Lqe5Vqnlhn826P
#v0HKVtt7YFRudgimHRYG2AWiuEvRxj4yEJG8exmtfg+vlcBt9vPoCNhaN8sCIZqHT2dqrEUi5XnxHrYdHjstojBVosEmm1mp2QL4LWCK7GfWp0CO8fiePwT0BZ928zjHKJmD+7sTbAEimKMvss5wAKjIuhRa5zNcYQcPD2UXHZ1nWRXos1KgzwGhrPyb9YEePg+p7PKhQVdsp7M9cLxMyTOSpS/xowDzfy4e4QeL55dgPvN78J8ePhcAQsAnBr3hxJSrnYe7lt+rzSPRI74hfFT0ggsymqOy0BkIq7MVfQa7IveabQHYdCe2YDwg+lmMo1G53vClc4hukmiWohhz+66ArYl3
#D3sBUhwQNKTwWWF8Fr3VWVYquSMZI4cyYF+nE/1O5VYnOhRGNrGbZhPdl7eoliylcMHlkuyfgMl72FBwLSH4PxF35zoLGBUgYEThSShBZAIOKBUm4fl2qblJiItzUIi8xl+PpYHv0elOqzVgcUML3L9WjslRyk0WWLN3Wy8OrNcJXyEG7FZmwgwAXen9vtwam6nQuzKPYklBcLdwOUZmYPuXfLULQq2KKPKHS8gWxm0xSr6L6dyoFvRnvCfZ5Ogu+T7k+glJ+KAePYxcaulObhrJP3p3Yg2jb8RKm2BqklKcRuwsmWddKA1KMAPtJ3z9zug1rA7gSyW2mZPwe7IcG7Hs3qxf
#lvpj0BAgAWBglWtQ4TFaaIUMeHgCm8i6Rxy3TL+WSlCGOJSlTDOEi7fvewRmtHSQECDZDhYFHQi9WxJUh8BGiVKACcghlty65Xr79KlcC3ZfGhS2HnbH2uy11c/5vEGZM57JNODE3fMw9++tRXISj7kJdNomg1itiTbWEiiMM2Xo+hEQF/lSVNmf2hDTnFL0fsS/lmCgbEYl4BwwQZ+mWzBbPlPXMLwGn4k21poP4BbWs6SMAlm6U7EVywrSg19bGA0AIOuU1lvBQ6at5Q6QkL3guG2eXN5/4MoJS9lEQ3sj78ALM4zpqkyDAYFoMRN/LRcgZT4uaJqBm8MmoQQ4ArHa2tQG
#8URw7enTusgjMMbwKLU2aEG8gpco2os1Gp9dikRy8LIPQRMzPmOOppu3C71DxEtmxk5IypNgUOtgR1OYsSI4ubgaRXFh4Lsxi91pekYQEYKri10J5eJiHODR0lJ8zF6MAZexDwamM771bA8YsIQbwo8A4gwl+uxn4HuiaSILbVjrnS0WE70UNiOWz9XK6YdIhvRgDJ+HIHuc6jKZfoTdClUGaAiryLzhpNyoOmtqh3yZqoz1SvI0ot2NTsEMAMjfILifpQ+VEbDVtWM/ZbHVhc63ev91n8HsOM/XzPDZQUXvevlvYudij3OJO7IxT58Rx0KIsgbWqxTPygiI4+HlOcYCYAOK
#Zwh2lPFHrYYrnQ3tzwDH9rlHTuhhNJUKHQPp//NJaCUxnMj6HBLR2JXvQ1YJJaucfiQ2xWKnY+23NKzke7TzP42kWWpYp8DnWkr20xtWE3uYMSsOCnAjlHJqjLEHqMslbJwBmUoqYbqEcMO6UGOIusUYDEkg6Ih3olhtT7UOFO8qWtYiDhvlXwWm/xzUcom/Rj2q13nAxJiLnJs8TkGMZiBQY55LFdg+R88sHYuqH/QCykb5jDfRRVSWciEXsEn/bHFzff12fnU2m76f3oQKB5rqfjNx57XHWP+MXI0nLzjEBaqg3aE9hCUrMkrHo9q05n8AMHABck5mIy5BI6kCWoApCeh7
#PYzROEYDfQF9mRYgu2iVKqu+57DVVVlAsevpZe6vD0xkrsTDJd/I1VtUCx3yrpaYETWryX0Ieb3kpV0jmTE7NAKZkAii9tzsnjMxPPnxp1cns/HLl6cvx9M+Lv7wW9S9GtrMbPg9hYKLySwwY0XFkMyT6ZvMognEZygBgqSCEuMQyOlytWUa3eAlLAjjNuMPprkx0yRZ3VZ3UuoUPkBHF0CtLrjalCBnOYTwqF8Bnt24YFsDGBd1aH9no/H0FNRmWP0IIemVWPrtSfW4wXe5fpSIalCq2584g4j3vQRX+3IMEVphHqb5iu9DvRLVAPbyDXNjmBvkwVNcJffSFADmOGK5WGZl
#akPI/NBmzFK5p70OTF+TdE/WKiI5K2rBg8vMRqPNxogN1rpRM0Cb+KME21XIFhvnMgEBHssiEMpYGoZEbyAUB+lJl4D8MaVCKN+bzqooo1FF+mwRzt9dvANwOMT/Li7exQEeyrT8LZpI4+r55DkId3HDAe36p7JEbxiRgccsc7kasIVOVjwvfGboAsBi1Bqxs+jdDWI5sXUojFZsh3O0l5gU8nPUkPiywu55vw6gByJodVouIQT7IMFZn8QgGv7ZLSUjUnbCiNgTDxJlFG+1BhcfLcrHx1Q07isDe55Tf8+5MGCi1pT5eJZiqhkcgyo9jE2Zb8PsER0jwhBvlxzYj06+YCp+
#+vz0N1uF6GMDwqKvYAWov4KfL3kZsAuZaQUwToFNvhOpDVUfyxyi/0eqnSrbLpPpRDaco0MXyVytj6gjVrReobaPG7ECwFCuae68rtYcRPHcrLZ6Pc320oTKb0TH9JpVlB7vUWAgs5Himd34fjJ7Pf129hOWq4Cdj/6JKoLfYDqqofWsV3+6HUPUn4NxDVhtoGINmQfmGVE+Yv8KVhFzkdICo+e+EvfsT1hVw7RsK8TDygxWwSHa9c8MRKym8qU38TFMlGGVAf7H3lJqATOrtuB+bYoaOpDA3VU5qoabBcg5hJiEGiHgDERNltAHZezTiOxlXq3+IU6gKLQAGypXWGoGSBKY
#raFlFXE4/3YYe2NQu7Lj2h8rV/nIFBG9PS7KoO9AYnAeEGAQOXP0YS5OG3xWsWF1nURz51IRLh3YylItdMqNoYlspmOEQV8mV/ivYEXejoRwVDs+7fhgsI8GamZTkQMGyGjJ1Z7nuc1hIbcgx4IqkwqwRg5moQU8G6bXMDOAEpDus2x5PrzRDzy9EXc6DaQiiYhZqn9i/8La/2YvfX1EptzvSbJhGbGkRkxSGMVL7PHbm6fPZERPS4PfICHspE6GqDY7u6dP2X5NFVS9PGgbiyXI/hC9/gcIdvaACAOKGfMM14khOWvofTYPq3pVPwlX1JoFUL9KqsBfl9TEZsWjevcZT/nH
#B4aBd8tuxIjNb98HWEOCcJqdpiF8c/u+Sfy15thriEAeRqdD94sQU2BKS+UNNL3gif5qi6SYa3YVvg77dPpQiATboBeFGF4UyfBW7m5D2Qv33CNI9DDCjpE7zNwcGqjbUom56oGUlsgiyiMAJHXGDg5ag3vQ5KuT716//PHVaPgBk83AYG9FuiL0bUPVO9f0eYqCW5RCIV0rW8wps93iBnDHr3LvysKhDhdLyBrKbmael04z8FrZ3pBmuLWZKoj1sY2SeJ24/PVX9m94W2djgXglAGfqcgBSeztol7ZP7LChGEewF2B8kL2KpZgIUeM3xttpOU1C3rCZgei8xgbRQrI0MCuY
#FGStKoSzD6Obq3dXZ2/AQUH8OK3TuMAo0qJgQKwLNgoTD4mtUD4CbmCn7m2YhsC/118Fk2Hd0GWEQcStiUswH0j5/93T3yljuRTwLkRHIP1yUzDAmUl3bfOMrFG4unl6/Yvn+7GM2aBbx+cAzL2NTRDpNrIzt5ktW6qnHlr4tsXYZgO7qm7YC3su0gBrKNkCXRRN58Ph0y/YsbMzV0dbii0sYtq44hhcH5gQWXULUbOsVE0P1HedzWknP7yqS7lHFb9s62Q9wmM/AQykgox11DRBHzZHVrh0QHiUV4WEWo9Jznq7E+MFh08OwVF4zE4m/rYgl5SubU1vLRsw98SASQmickvh
#qQu1Sm0J4m9HHlHpKd8TQ+Z5b6EFXPSou5OrLFJAAsf0kjpSn+hFl1y6WmS1SY3C1BNGLoxo6fNBV5cLMzobqY7Ys0D9GdbmEddIPTtWNmD5jqfNYnVh0RYTQu/TwCZWUulN2zuhtasCK3awYKzaxmcRVa94HZbt3VaCvgQ9Kmm437OPYVGUO8dyIzINUMliBRtzkNhF2LP+wp6DKcj2HVCiAHRqg6XqxR4HL/MeemlPaJm27SWN5YghZhGR8/H9zZe29GgLVAF4quR+T6BYax8gaRcx606cga2zqUyYnTXFhDS2JIsHAkDdEr5mnRgPT0w/QoAAfK1EHu7gQ2LWog5s/ATd
#NnntpQAAKZcF+8df/vMS24qw1+off/lr2/1HHyTAhqKzZT0uzZr39Nc7Gu/hOOqfFlgssp30h57LxTb2HQPcWVBskIGnv5EPjOvuEhAQgklpigkL1KkLzJhhbVoemiDAXLbns7ufbQumoScf3whei9q31q6XuDaVWLODr8DAtzVchnsRXQ3eXyHoLdE3/QKHWR0NIVTtTGz3tbOmYUPpOBvzdFX2HLq7wWMxoTCXkGc0ABCJxUpbMrFnQqiB2fC13GE3rj1dU/M5lWpL/JVZ9SzIKehjIGf71j4/cg2rgymmhc2BMaq64fkelFKNXwN/tG9u7EMXk/eWyZVts13ZShHfh9oX
#v/Au/tA9ooouafnzQajtx/YzYgv9ngcUI5g9wp4c1080eHbYB6n8p8RDHZZo+I9RVEvoq0/Vp2Ty5uwpRl1VAbsCNLuidOdlhYKwiBuUuTeATvN2VASKTdNBFMOVOowWmszFtjk8ZDsdcHb422p772vkdoze4jG14MmrmqJH5So68qcHYQF7AdqFyRWQ2ro8M7AnhOItsD1gH+KL37diwytMUDQ9PqDNAj4+trHsd99NxDLVvHAtrNVEFQMMxQ87bgu2xXIitnPB/3MnG/AzKbFQsBbbFFXr6dOmGPo6XIe343fzQBSIkSdl4F4goa+7LCZ1oP5WbFNcy3RHLcEDtDspTxpX
#5XAuUV7D161TDFdtoBW7plR7mMDHMfadXANISEOnQYhvpGQVqa/SjlNGjojxFJcZtB5NU/OOU26GrEECFFe5yk5eyCwDc+HUALbj6e8YfD+T+Ik4UJBWMoDEHsGifQPFfNWxSASUaDzraSDiQauJmgPL/CjyXBsLmQxaJaO8+2wj/t51qz63Hw3hCVAy69UKY7mcvoH22Yb+aO2tLqPW0qbb43NoEv5/L+g8wXaQ4gGGYYIz4NJJjipyVtOHcisK7xEQa4imBTYldOVWXDLDLRMueXt5fVzjubPV9lajfzlOiWziUkSPZYSDgh0rNRXxQ32l8Af3zB3jpvZhqZ7DTKf77V0m
#8aj8DeYuMSEDkgEWI88LCuQZnuenDEDjUrKnv28IEJl7PPHPVAmhJDkKpkR54Ki6VulPusTqUKijMM7AuO2RJsJir/fwcGK0TKKG2iIeSW9HEVtKRTE3VbPqmwnokLmzlu1kNs/w6NdjCbKwtYFw04SNf8b+duk5eIKHB3oKDLbn4b4uFPy23udWY3NtBqg4sZTLVOpiK3YHKLqD2QrGUzl4Iu5k6GIWOjInmIuM/LfV4FKjEaCD5sJUA8gYQCCYgtabKl+DAHRdH5cPcUjx9fCDWDaxZG+SoQ4R/Vl7tE8SZQLdYBvmjdqYqjFihrVO998TiKApHH7AMv1zcNcJmGgQ5vUx
#rX8DCipDJ7qqSaoBrBrha/Iq1/aEBsqETQ+DHa84t5/UEUofmj48fFHzPpq8nH3308mPw+vL6dUYogEAF2M0EQFjfL5gSM2sPwzcRXG+iCxN9Cu80qDQ46GMC+dOclrbe07nEZq6c1eI3u7wF+aw1xz+MOZGWK4DnVxIyJCSuQ8MZggkpsaz+ojrRPKN0rmwAg4Gtqgurcgtml61e/xPX0/H08kPs+EofhcvxvbECw9lGy8fkPQrkhYNSwfpC+IF3vRl6mK025WW+4unz2tyHFUu46iURf1NZylYq0DnC07PiMhX/ECKyDYhGOY5y0PpaRIQEJwNnee5d01cbjnaRfHRZQxB
#wfRiOr69ub6aj+OxxvKrq1HTsaN4y0OhW1XOJlpmiT1+2lLWH0Cc1rx/wSU6auqwefq0bRmN19+//OFyPr65juLb0c386nZ6czW6nV9fDS/jeZ8GAslRQvxlmqtb96gwGM+DC3o9vLidDBfjM/D8woROkTeNAWjQAxmOlvPbWGJ7FMW+4OjtnaVlQBwrdvD08pE7+t7iivoqiAZ9UDV8PHi256SA7TpJNfJLSHL0R/VcI1F9lSXr/iyX8xiw1tUn9gsms6idLkZY/0z/u7s6ahtg89ALnlzyPCipZAws9S/g333YlyzCjGC3aU5Lt87twFRR/HUGyyvDbu36WqqqJQ62UpHw
#Vqmjg5u7jpHiQ37oQ+3x3eDdQRVjjeXsOczbEFrvJZYrQMI9u96VP/R+wqn8uDzCJFiyUPizFJhyceDGHrSrCpX2eri2QTtabvuW/oNIV8Gj9x3NTq3iR79ZiQC6Kaqn0jlVB9hy3rpoymKf5v3HcI+G6XYLwpL3VltraW7GHGUNs8oaoiGhO+rQaVSZVNJI1VjJCO8niI530HS6Z6wBHOpAerHiHY+M4Z2ZNXI50p43JRDFrkq6XMBezwbGixelcTdMliTzBxeF2P34ig+KQX1VYlX5iM0gamfijvyY6gOwGpB3MXvL4V9YHwRoeti0vRhHjSk4xtlPr94t+r/CknVzf3DY
#7tJlfjvNox8QVRdIHY+KMEP027F0jZF0cz/dlxCpMxC5ERuJF22Gu2ApEgEWk3JVsIMhoX5dN2RXGDuixdhh9DH99vsfXv/w/bfWPsBgcE/hu1kvhNJ32qowaw3wNB1QeC/W6/rcLZoIvDPJtExZq0OPeLRztI4LnE3xAi+ETKt8eHF2CT+wlThUdb44Y46M0pSu0uH1e/PmRGBLUdjFWeTeUrXbiGFdIXi3xzxMkwG1ZWv5rMiWtV7CMGdWFp6sWB1gny9G88ZlHBFjj+YtFxOG+6MSL37LN4LuLkI/CKH32zl1UxyejBT45PBAcsOgu4NJJD15LmCuJrXHlHqO3No5rVyk
#NvtFGa0Bk9ihmttj55jZqh3LwZEIEWaXqtV7LBWJZPkQK75fyzzQaXHAPw3+Cv6pNPsM7A+o4gG822xRxYG706bQfPmId0l3foVrWnEB/LtCprKQIegP3LsxddTfjPJa4U3hIPIAvA6+UZUg99b1nc6v42jeTnhQUREmQgHi3dI85fnDOBU8YOfgBUjFLJmnHCLoVjHSUVcCdHfcoeTae+6wlSUhLHJjU/bdHM1gC/quqwSWkIwF76yE7SbQie0qeN+0MD8/6yqb0VIJBo4pYYoqkZhKpPRxV3btfPHHMttT00x4Z1tk3kQsxZOV6QdeYZMG3b7BXf8aTfEwwfaLVFrD3WJ8
#zk2Ch6udJ8RrGnsxJQkIq0ay1tDKnHpL8zlWvgCP1IMx5zqiKCqvew/JGQMko8Ne5AFnGBxAeGS9dfenoB3ovb0WWaer0cI312LSDDAU1q9ZnTGpUik8eZZg6YhHYB4M0ZcUUXWcGGgzbqhtthcNwyvJUfsa6J9fbEdM0C1zCNUT+oGdYSuuqrsxqPTXz94dXz3EoigoeOiRCkfOanp/FyrmKQHURnXeT1WZlcPlJfOLjhE7F8LMUhZvYkK9gPCihsprB66nl/W9A01Ddm6vKBLHZCl93S7PuaVj9P3sWjIfvy2aVrnvZ4iAFC9FHXgeZ7KOA7Mw6REQ1ruUXXarkxvn647I
#paOCOMfYUH8FW27wwGHB3N2H9Kzj3cOkEfFWijQZBTpCiEGYzVIC0Av4IcI/FU79jRtpr+hpOfgwa0TN2uT/d6iiNxMDwysaT7JL4P0/T39rrhl3+1mHnueL7qm12cGrw5a3JuqefAEoHMIDsOTKBUMQW4qtAhPR5ODtReOuOTOnu4oM3bpZhfZ9FiN7OA+E5ee+WBzLcZ3Rb6UtZH+to2iKt51Zti/yITbmPJkNbZjXXOXXF3O+B+X0n5et64aWmpS1RuLdH9NWWvdhraCzxd3DBQT3GLjbPzpGQIzD5fJDvllF7ytF12cnbSSza3ow7PHGw1WoGZ3AB83Vaoj/PbB8oE6g
#Pn72cAA7GOEF3mlK64nt5s8M30E6xC1oN2+u3xh+4vG2QAqY+HLUrCbvYa22y/Yuv7qWb8Gv4UuIve/x5lxsjK2JPerTZtv2PPTeOUxMu/6IivjYThUrgbZTJW9dLE8fBwCpbl7p4Pd3f/7d/wJQSwMEFAAAAAgAAACcXRzs3cUKAQAAvwIAACYAAABDb25maWcvTGFuZ3VhZ2VzL2RlLURFL0NhdGVnb3JpZXMuanNvbm2RwU7DMAyG73uKqAdO7AW4DY2haVQgFbSz21prRJpWjgOMaW/GjRfDlaJ0Ez4m/j47/nNaGFO8kP2A5rhqQ3FnTnIjd09Qo5NjsQZGH5ou8re5
#MXukOvpDIdD5dnKrY2DsFS8VZpCBuEQfKwRqOs2YiB79748MqmLT4Wyvtoqw287A3vp2+AxvYyvvVdhUNwnI3iuE9xpIMaaKQxsu6XuSHkhaTqk0sxvr8OFrdAOh1n7K1S4zkLUdHusBqC2HGLRF5FkMHEkyKiGGi4jGUZIF32jWGkgWce7q7x6ht3JWfmK06PBfuBucBqO2fSKWGcluGR1bliz1UVflLD1zp4ZWDT6wPaT+i/MfUEsDBBQAAAAIAAAAnF0CluIyAh4AAP53AAAiAAAAQ29uZmlnL0xhbmd1YWdlcy9kZS1ERS9DaHJvbWUuanNvbs09y24cyZF3f0XNHBYS
#INLW7I0+DEg2OaJFUbKoBzyWsahmZXeXux69lVWkSGOAOfgP9mp4L8J+wlxWwB74J/MD+wsbEfmKfFR1U57F7mFGZHdmZGRkvCMy+d//+V9/+VWWff2m7CtxlHeHm81FXouvD7Kv35fN06czMa/avP/6CQ56IaTMl+Ko/fhyjSNePg8/P86bK1Hhd4fzeSeuVqIJh/xBSPz+d3n4xUWLn1+IUk8xKF0Om03b9cedyPu2wzEz0WQnTX9TXq0r0WVD04tO9vef+zsRzH256cu2oQXVj2bApej7sllKGohfn5SN7EVVDc0yHHOZX9OQy40oYUddCGIlFMFmQpbL1JeHQ097w3/r
#vC/l1Sox6rxcrnoc9gzQSHw/yzui+mxo1iIYcJ43ywHIqNDsckAzPcCgcnkLu61lnzdF3hXxfk+6TtHao0u2bhsgdpM1QIg+WwqpSdJnN6IrRLOfHZV9L7JrOJABTz+7LEUmZAZUE0O/75/OcdVKhfLVqirF/b87bmmGs5pOvW0W5RLHPKefhi7HY8xK+rYU3diUN21b9eUmmimLvBdlev7Jx6klxcctU7YsmZz/WkhgaiDG1XqgmZdET6B2dlOKQnQrZG2g/+gktuprsSxl35U0X+5lLczPLvu862vR3H/e2wX2rL0aYHRPmBO7tWv2AcMBd3M0EKFOxQoFsRZVwWGdt0sS
#vVdd27frFhZy3x3O24G4/axZtOrjZ20t3uTzZyIH3IgWiLoUZS/YACOw78uqWrc1oJbNgbqxtsLRl8O8NxPOVl2WD4ul6O4/DXUPTAlzivZGZkC0rBk64OGmXIrseQWKBVi26RfAtv1XDtxbKbrfD0B9TZvDYQGTKmL0I9gUKCCgwv1PIBya9e//2hREcvg9b2ABINC3PsBLUYkrhGjUQ9sYFZyajXvwASjNdjx0wFk9fkCorfsBj7aziKUmveyBB+wUXGzLBNAbm05stH1A6u1daiUyNwR4pAc99gE0sKlXVX4lVm2lD9ishF+BgIHyEXPDQDhtJhb5UPUvgJGP+kazBC1W
#t8UgxwYykTipN4sWmLMRma/JQAc38AtQU97cf1pVfNnjAeSrBnU4bPSyBtFCLMoG5AsMTvbCR8GfxFEAnoqWr/NmSC0P9ve1qNvrvPIkAT7eO1H8CPOjoYbFp4dxYXivFiUeLeA/GCURmSf0m2F9rdUz2VYcw98PICCKbbX2RlLiVvJVlRoVczZi+g50WGx14ZvjSuROLJSgEWzk/ZVjkWgoo7qdQTKgtxdMftUJKXrNOziEc9gefTA6NN6SmRjSIZrKsdRk1zwA1EfzkLkzzBb3nzs6k1qAmuJ6RpI2R+UVLHWeS1QDBS7w/XDdotqTS0Fr9OqoR2ZMYgY4gKKts0r0d4gI
#UBiQWyG+12AeuQJmDDR0BaP4y6a6PYMjx1Mpjlfiaj1vP5LbB+q3VF+QeOkTa+5Eudw2n2GNYA5JURqlqQAo9IEB8F8p6kz5P3xJoGdT2IUuga2uVoG6IpyKAb5Qzs3PP/5HMCHJ6JkabYeCZFdCybYZRf8mvgeX8qorN0YMjuBXIHg559LNhsNvZ4URr7OZHXLe5gUo17OmKK+ME02b0fK9FBVM9/ZzLoBshdUs6ldxEHz/WlyRCS483vmj1bp/yk638e/dYLiFkSiC7unyYJiyTKAGGQbmsz9lz/OmMWsFeu0JWnyrAyUxnXZtQU3c/9R7vOcv5kKKvAqGXLT9CF0uCLZw
#1EF+tbtn6NyUUtIHuaTf+yHEw1+EeMgHrl3tG5GvpWdLEOu61G6FN8octhKOdmzclB1BNfO5kcoB8tyXQe5n79GX60SGPl+n5AS+Qg4oGzgeZiINZ0LYIlCEe35W8PkLgEeiDcyVd/ef5/DDXNwgafY5rjuYqmhgLMSMZHJPqUzJJ+9qsFKjR22Wd05JQJ5l4SYoYVYTMzwfhTsnodoft0GW2/R5xWttMUaJsDs1e2dUd7ZQyFjkUPs2ii/+qiuv86tbCoIggkOuhl1n/wRs3DkNnJiRsAJwooEHCFzPoQ5NsRUuZxUE6HPIOMDIy+SwD88oYD3bOx2aNU+R+ING9rR1Xogz
#TJiLuxZd4iZi8RSWM9GjTG42YKWVbbMnF1JAdGvQERPTGTJHoIfKXmrextV1wMS4O9+6ElFZe8wY86CdR2AQ//cdOM3r+0+yp/AQwJfXFPyjGjSaDNT7s/tPaxqBUazSg2wt3zqQSsTl7oalWN3/1KGB0r7M/SenbEkKDk3AiFkAropBXV6tlzB+WS5BYdc5aOt943Ma18ssliNafxZFe7XSprERA/ebPHWbdJt80qX8Jz55Uvv689XkmdhU7a1n4vThamGTCXWoJxkztusEbvrIDtMxLoRE+6RNINdvoQ1cZJiF0M4nV0FMe6qVkGNB4C2GHA6zjXo+QD7gs728QuBEzpCz
#NbMHsb5d2kSMV+1G8OjS8oX1pFB+DiZmx8f5tl4A5sSVqXg1DaWqcEvSqpEd8A4SIuhq5SNJkfS+824pvOnfl6KaJybqLLMllJ9q5mN0hu7W5fv8nJ20GTqbmsseWSP7OAWQUoGv2rLpnevmp/cQ8AaV9EOA5l1/8hE+6tT2TbLHfAZeUHsnpCRtQKNRQw215yZwnpUtuHxodu8GpZb4sq8FqMab4xVytNSekPMROBjy9DagwRYJcWEAUpkzNf5omEO89M5f7xnQn+vXCRk2Dqn2xzGNaQ8e/Vq0w3Eyksa9A/oDec9Bp1L8oH8/YENAXFZtZ0eg9HT8eyD7n0Gq7QD6fd3z
#ITMISfAUdWUlLOVQthMUXPZMdHfgLWwUhCdkjID9QLfjAaIdOgWlCHvts82iAmXHDReGSzJDe5o1WHipcOaibCiqEh2QzijHORUEEGC2ruifyw0eh+UWHRToeg7yPlDQq+nsZ3BcyLWzvFl/xbb6vF2U52VDZZG3fAatXCNOqHOft3uLkkXqWi8qnmYJZUakn3/8N9JOh0EyJ5iMuYhuuLJFpi9Jqz0hJ+ImOXOuJhIdxSonbjT55TGcKC0CStLqSudX/Tqfh9nGkckj7p4DpYoL2+FhIaSrdfKiv//kx9Th6LHyoRJv+pY7lIlBZw2IxBKcT7mb6WRTwWXd5F3ZLBU3dAVE
#Dd2cPAPR89xIdXvZi81xS0yqw8oO2Dz7y29+oEjjL09/4Hhj5RLA7q78b3BxrayDlR2whyh+DyDxlMzWmBhBgYRousUKD2iAAdgzWK+tNxBPYaCK9Lwcrq6AthSIdYu2AkqTlM2XmJqqWkxbsNmvxbxt++/A2e9UykSVB+cityUSUjwSEcHaCz8rxDdrYCRhWWcXYiBLg7tZy7w2NcdovdfiX4eyE4VzCE0WSvorGFVoIQvYE8DsUJ0djMJ9j4UKjKIFeBiF8qm0R6xKhcQDwAvoO6OYNPefwGelkLTBIhlP30UkVmxe6WAHCDvv2lAS7Ayt5L05M9QYa/T4ch0AE09hlAuY
#1Sy+ccD3x/F5n3cNloUR9AswBvi7toUjpx4AoFqyna5qhbtM1nsDK1kuMG8JH71t8uu8rDDjqXMByDSoqP0TiErVzm/ofbZRZ0n+Mjp9bxsNhp8ujPkOnGwFkQ5WAS2Ei4MoAZEb1Z2VjsykQciuulwzMh4F6ApyDXQ5LGrYDWgDTNCiWutVSLwUdIRKhvdVOVe4RNirY3LBSBur+it9JZVU0iI5pgR0fb3Qpd8srySqKfjSGuKAifP53eAmeuQy7vj/e2rN4m2RKjSCacVR5QEw8YZKHxzDghIUBitwkhYlfIdY0Ei5AVOGCTCtU0X2Sg9hSKSFSrP1KfDxAHbqX4BbkWxI
#KKubaMsLkBQlI/lyTEIjYFjQjcChr1Ei6rtDnIkeYEql3OhH7d4Re5Uqq/Ac3J62EpOA3gAx1wSHOXFa6SMoz+26BteRfPWvpkC+Br1+a0r6ppIjMWmPttrzFr9wIdJbSFTF0qce3aZQs30zR5MpGGN4dOMEtSX0nQAmPkCJUStc5NfoKqjMKSVt7OcX4iNZfeU724+N6+Mi2bGqMBusCKhSMJPZfzZHBV3oNJimod2yKNprCTzvbX0petbxqm2lMF6UnT3uRO0MK8iQKAp0HC6Ktc7OPQhbUtfY7+I2u3s/ThpSgOx5fguREHEYerUrsegFeRoYQAAPuvUevgflnr+53Qg4
#+HrThyEORTaqAcZjb1XC8gHbuGXfW8IcAXrU/9iRGkhnmHo1QT3aCuPzK+Ue1QGIdKkjB0MAm6ESWyKRV1BVAZFRSVgsvUDkqpKrmPu+A010gd6rKesEpNdtYev7nyiTbAK/sWyHl6FlJe76/jN6ULajJEjP+t5OQCrt2tGxKq/uIHtnNCNhhG1RAcam1BIX/bUt1AUVf0nLvt5BP1wYLJz4mNGwYxLjARJhK1t+wsf1cpX9qqwWQp9dzD2uo9O5Ak1KvIAl6Nv97IU+KOc62OHotmp2wFrfAs5QWlOVPkpH10TOc6wJLDl3S441nIMZAhXJ8j6O5IFyKvHMvQZ5CmbWJrSw
#hFUeRN9ftL1SRrzWzQ7NV5gYI4vCwjzRlD5IjQpCCgUZaA6ssZznXXrKumlvGpV1mgsMpH0EVOrYro9544NAAGGFvoQ1TwEiem5WJNBlxcBayWAid5Eq34TQc1Xvejhw1afL8iM+5AtMDn856ioQ2L6B9+Xa5vXSPQMgxjhohJ2Hus6726RysJWPh2oJdKip9hTpCybuID6k+CfxSklqugK5HQwX2nxUaF91Jc44pFSbkiMluihangemjVJYik3BeXDr8gSQU3AvHCAwmLt6KDjpqG9GE4f+sKQ7rYecNeAul4VuqjYs/bZZ3n+uMGkZmsHxySzxPgtZZaZsvoqNTRc9NV9p
#GTn40NgAwAqdPqx2YB1Zz1Uu3ZIJgs7BVTlSUxlep4ajVVZorWAldLfmBwMcImrhKtnkIfz84993VPo///g3yjX4iOsVWEPs3aB5bz/Yi/oBNbUu3VhikNaW4H6hWphglwQMG7FFZ8XEuulX95/As1GEYppNuUKRlTcKT1vzQB+QABofDEVwVuZVu9zm/k7LpoJqlUQC7MT5jsDUJdDdzJ3uKkJ1pHMhvCVp7mVSEtMf5rqoObu5LBF8LGkU6UWyRyAVj1NE4PN2Gs0HRspo2Ohfiqko2LBT2nlf5f3Zggn1H9Unf6Ks12gIBZJfTHDso4jFeRz0eCR4U1UBhst4WdsVDRK+
#8UmqCqBS8hRALiuCdCNKKXTtwuTuSbWYysDdMBn3XK7LzUYUEFABhl4GzscbVui7fGnSXeyESG1SeCY3VhPkmY4RqNLQZbq+G4cNSvGzGqfNV+6YatuyH54ETOwIi7Mje2oSm5I62PuSXelbYQ/cl9NilILjhkslzKjBKdT02dh1p/3YptoVXsG/Jd6NCDmYqijJ8JTO3vqErhdykrU/NJq37Xi/QDEmkOgPPB3BfVoDpJH/JcXfxYJaD38ZFT2/dZuGmAUpEo33RKWNPrfgtYYY2QgzEl+2l5FOwi/f1NmqG9lWcicvN0JdOowk531YGg6qASzxHGiXsFIRQ0IKe3rGiQde
#7aQMVRVWH75U2cW1jv8jhAJas0aSFDqOXRaJaoIG+bYRHzeU5eAXcEGngs3Duh+WnLQKxBICqxto1NQVWH0rFVy7ZdtRb5SunypPyWUPxyftXBVITf7S8kASVinRW+e9u2fWFj1Xg/CgpDZAMk4LcbBw/KLOX5TgkzTLULjpO+URK2nOZaYm7/1aTV8IRLrTIm8COB0cxaup/7uYbfpCcTzTpd1PrJWjG9WopFOXjDEz/R0cT4G8pZIbShsFGU6vF32fYJrMI3azYrtXY1P7bLBcG4o3SjYAFGGqeFGZCd/3inelQn+XnvP64iepooIc9XMiwnkAfZWlVD+PWVAfnDadpWY+
#HcrbRUITOtOBM97YKjGb+3iUHrGpCTbCrIdbbxTcpNN04ohiNJtbKYaofh4hcHSJPp6ZrhthzDzCVLZZjrSvW8CVjzxmLfioiLG9AgoV71WXPLD2XOBdFHRtozbsBGHVz5N8O0kMxbfqk218OxKSe+iodJN+diCRq9pyqlhAn+SScyFT/MEzX6P4MJBjGCk4zOOIaf0QmXAMkLKCzqVjqX5f88tQ1qn9YsKfm+MbAHXd04Vdfd3CXTbC3prLP1y+OXmhLYQrJyBkW8kTI7dAfv7x70AZky7DEhylnBt9OTi8RsQ4L7F/dyEgyLCYzRxkY7mWNJiXxu1yAJLnGMw4BTd/rvOv
#6ZcG0pPZiwNuQfNhNM91Pni5Ia8DAjYc54rSQMKkVAhnB8I5YJZwIZgk+b6gv38cyI6Np1NYBBcCzM/8AsDYdLwMtiipPmiuRozyDOUQ0/6jSyU+xI/Eeo4pHfJMD/adTXqK/kSeUjFd3eNzL1o+26Xrt880V6FihPmtsAeB4KhHN+6m9uADcrvYAiTo6/5O9Hj/PLI36GGd40UR0qH88r8uwnlVEnXFV3cA+iUTrfQoYrLGUFmzGCFgon4YZYg70LXs8YXJrYWQIg7ZARi/b8T6egLdZW9dJdIl1OA5SKBhbd6z2Tucz8uqsNcNMImHNVBprvKCyDIIir668DvaOTKObKAj
#Z+ahBRuCi26N6gHNmq/5wMIFYQnfLNq9yZyK3t5WBP2U/P8SfiAK9HjNBIb6ziEKFb0gwg45rD2FV2PtLVBbX1eoxAzBFKu+ba7j6Gei4m9FYfU8U91R6vpNfCm/iNCwjkl2/9NiEdy0Var9olV1NactbGIrHkw9lC4lkYKnw3/Vh+pKj/HAk8aMO0yOOqw6bBuNbwIr/49rV9dLKnl0gKJGlyYa3X3iCpyplgab/MbNldK4a7UpdcJvr9k0nCNsYsN1AvNkVO0l3PfwDD3eUqQnMRDIH556M1mf8LmNsamePmMNZ8np5titPmSK/kSa2kKcXGZM7+3EgAkLvWMXA/lclKoJ
#/bTt+uv4dFv/S8JgkpcE5L21hVm9POkFT8+1KKQAbMOAudI6l+2VZiEgxqwRe/OBNAtaC6bUlqW+QYTXC/RrOt+DqHg3TB3zX7jbgabXTqOx5+cD9fHjm3Fev2z4eBwOOKW75RdtH/Y1oMbJ7Iy2K7Brz+TnVGmKEYk/3hfkcCfTJMkMbgyM+zoQ4qmYfyGqgrTA9ApBh4hSt7YmFDrPyS2c1Q/dQgxsegvTK+y6Ba8qPplKF2HJciKTzsFN72LLGrtuwz6mpZumnYFBBRplc1TGxLyLZ4Jjhqm6KUc+hU35NpnJpziBtG/n7SchJ7JDnTdXzYr0d9BnNKKzRyZ/gfLXD4fy
#a7A1Wj4seqmu9UzZeZUhhHPD++R3wyJfubyHeofP6uv3Zb+y11cnWz3OmhKrwOUdsa4fSZjvpI6WFyyySMzjR6iLkgGE3W5/6OJuW7AnL+mjPfbwoBvEeRwDJTZUlYq0U4TVRnxUiu4HAlfXdW9T2rV60zB1Ug0VIu27aWAq9j80H5ozrzzW4IHmc+H1tM9FO1e3PW094VC/F0OZL41J7tJnKtGuj1RfIGZdMuCFmRtuovvWG6Xcl0uUf0aPYAq7EkQvSZVXXSvbRZ/RvOCamk07f5vN7BNh1f0nKXt1xw6jAFBAN1RaFn4ka/nSQ+8NdqQ2ebUThuaJUjOJRQIOs2gQHnjh
#WXhkWnwwCw4JHzZUxljPw0uFrrSUQiHs8bDBuL+sO0OTX6fXUbBslqtPdfefZX0U9w5vJYKgZ+/abglqBANnzJjWoix8Ci5P6k1/+7J726Arb8OCqFKD268EgKdbkWGzJaW2vdhW561VTVC3t5g6Y9JwKvHVIyVaEg/SRassI2I4y/s8iaV5FdhvLbS53HmO3EcPOnmw0Td/Mcj+CNi8M5mxmaqnmM4evE2pMuMqpJUYscU7MTdHvqc3nBsVWWbSmRJNdNVVhIs+y68FKtTDpniXV4O5g+s6ilyAOL6cKv4s6aGqfIGxLoKk6IqAEknoqQMPDW3XgjD/DHTUR50miT7P6kHd
#LPeakjDlMdSiw8ANuZjefsRBj37zJHuqeOabx6m1vVd17Mrxp7/YurQVfetcMsOmMhpG1/tJCzl3Z59+8waP51GSXk8f23a7npRzULK/K0VFPJWGmaDEbyY2ZIOah2yHv8EzvpFvdt1IEEGNbeOpvw2LudmK8baMi/kPL8fRBwkhZgEAdmFcDGZrrMwn75BLlSuCmnLcjYycxzE4L28avjdeej0jY03Pq0YQdU5RP+i8H1wqA/vY96DxjTbQjt0YY41u0gSAXkuu35PxRL8/8wA/emy1w3oOyqwd1EsGAvuySKWjBlvlc5O7UeossbC6MFhV+ApKU9DaF2ZN8kU/fMAL+aQH
#Zi9f3P/14oQ+eTyGULx3s+s4uqICUhjjsohHZpOVJTkVajHYgRc6/SiJZ5ijxMEL/ox6u2pEFvVVaTjOwdDe4GnbXelU1kmxdP5z4pUO5/3hSMDi7gaZdgQS214wUe/Fq1LEzx6M7C7x+IJDJLs4O372Jjt58er05bPzk4uvDO0BKRhBdaZhjrcqw2qBfW4ImevXjpPc1R8uQOGVAF+OGEd504kbfyf1vekAhPMGpnww9UhD7AxZGZXZ7y5fXuzz1Z0QgOu8rNy1e/qiTGUHoh04GC8GDNX5QyUcDCbJMYQ3D5c8uGvQhEXeDrS3+aoDm9UpVU0LYGqfeUcR1m8bqf4eiiiY
#p3oRtV7zGzbXumPbnsf+CES86T0Cjl8D7m837Gwf6StTMPexB5h5TWMJCAfGw8i8xlK879pmeYw6Vr13QGnLVN+tQ8cqEnQoVSbfvCxCz47u45PUK3N7iUegcIY6+876dtV1yEH+1nR0UAVAOevMI5u4vrwfbg2Ovs77q9UDN/Rb9WyTajzRooS8iZW/RHkMATxVtZrP5EM1o6du3a/EuUvyuEZYx+R7zE3QKDAJB+BjzQuKmQl/DNJEEH/gMZgnZeXe2UxG8YC/9lsIQreuzwf9gjhoIQ53GR8sBQRhPouvgCojIpb6+y2pLaTROayq9qYCnmc+gn3DZCSjea01XSKjqenc
#5Bu5anujsPJ+5ev66wmVe1aHF5Fs9/WeAawjagTs7UZv9hgC6KqFmJq6CNwLV98PVS6xqiYr20QwduuIVe3C/dINl7V/HuqvfOgclek1wAd0PPwuWqK3KEx7De4gcfbWqAXY6e3LJ1k+pyygVJVkrwzsHlf206h3AyWhyIv04W4WgC69rlXRw3VjUs+xnkDaXdv21EJq1VH7YnraH7Ak63ifXkp14KErF4mPQhufSkZOEZQXGsHMZjN2RckEZFpHE22cyh2jOS3zvGyKf5zgwL29b4et2YhR0JaYlucJqcTyg2vZ9BdEl65xDQ9vvLWn9k+romYGEZ6hZDkKeF7FjU9S0tLw
#Kw7G3403rf4Aj/1rCTDi5COgSTmuBShuwY7Z3uvx7kGDU298kufbLj7Tfq1NRTcw6PYPLmOZW51sDdtSHr4o4IHdcjErXC2xzjT46NJRGqCyFwzqlgt3ku1Kxuvuu6cw7UpGe/bqYb9fdDWPqc0DO1EbWeodwOgcMeYrdD8iu89sT5N6Hr/Zn5f2ZoC9MpK+8xw+/xqfwMiSbKVdl0jDVocbL+DdD7D1BdSpuy+97/wGJnV4ruetvntkQ82wJsgOVf89QdSWwfkGcuc7J1rBKU2wu3syi32GhH/idBK5cWoR8hGPWgjv6AUpo5VG7MtzcTsT6qG4Cd1LxHDNRR0VDIEQ5/c/
#4R91wKEwQo6iLA/GQ7x8IU4+iquBihLbzF3OM/kqYWYb2fsuH8CFJZ7XCTQqLuk/Nzg7P987Bw/khkqNcNImXYgOt/K139OmaLT4CJGLyO7/piIUim1UxREjm9Rqzkkje7RFX6rtu43rQlyumprVa64mZxvpG5OYogcPlIdG5S0szYR8I/w7TDZ5S0cKEwvqEKPb65l9CNl1vYR46oe5/PctLCoeJsF9gDD6/HZygegaRIoZ+GITu1ZNQTwuVfWr0qhuCrOlDUfpsCmBkqt3dYhTyLnShUViEd56tmnha0ymV9kcZAKvbuPHxzAwIy+ditK8mqkUzEhcoLxtCL3axaIksPDJ
#73Ugrau5MHI/O81twoC6Ptuuj/52lKMcSOJc9n4iAkkzNOqR0oV5H1SElzmWQpsmyifTZoJozJ2gySKwhzpfgWdM8duHBmUMs8UHaIA/NOCtwU/fwE9UUYSf//mHr3/1w/8AUEsDBBQAAAAIAAAAnF2UXopHzigAAEr1AAAkAAAAQ29uZmlnL0xhbmd1YWdlcy9kZS1ERS9GZWF0dXJlcy5qc29u7T3LcuQ4cvf9Clqn6XBJMY8YH8YnqSV1yy2p5a5utWNurCoUC1t8VICkNJJjI/bgb/Bpw3vpb5iLO8IH/cn+gH/BmQmABEmABKuqe0e7Ps20ikgkkIlEIp//+9//8++/
#C4KDcxYWpWD5wU8B/hv+8o4l2R073mzqv8FfL8MZi+EPB6ecBQkvggVLgptQhAkrmAj+8sf/whF/+eOfgjCNWMRmLGVpgH8LWFosmYB/Hkw0NPh7/PCe/VIgxOMyj9j906dVXDA54p6JBYxWA4sDGvYHOfqgFzOAdR+uYsBOBI9lPfVCIxPGebDOkiSMWCFYmsKUlzwv2FFwy8S9/HAKgGBBp2wZlnGBa/omQ4BxmOfqZ/ysXv09i15MgjIJFvDTtAjTRSgWhzDfIcFGTO409P1sgiTSqzDhadS7If82y35BTIIyXRB6+IcABrLgJBSDtJluOItn7DGLgJ7eeL2+ceL0+ubw
#7dnV4XGKu1ECq6SDOMCQ4YlfCmBk9o7lRSbYTcbTwjr9GUe2nD4AVZJ7zoCqKybgH3EMuOSbMl0XgfqDe096R99zsdAgWjie8jycxew9ixnwjXiwYqh/5WwSvBfhfA0UJuJtAGiWhjHPORPAJB+ZmMG0wIrhuuB38EcT4/dZFr/nG8UGOQtg5RpTY0gRmPMhf5yJJbA5fnWXpcEpD6M0y9kCNjeVH3zk6SK7zw/P2SoGFJjg81WBCw6LAoZN6GwcE/zi6VORA+fHYbmUg6/D+Qr+sMziSE+BxwTOjCjyiXONuP6ErcRRcBouSjFfaWZAmKeIWzBjEWzAYyHnefoMiAUXKxG8
#YgKwIAjwT8CgLB4RZJgGV3wusjxbFkEEOwSHs1Bgj2DiVB50tdrgIs05yoAc/j3Rs3/Y4L7kQfL0axTDNuAZ57DXszgDusEKJsGM54RQtik4rqx3gwPJVEFNHeQmWDRR8Bz5C4BUsqQI3uHexzzlRJxwRbJInhL4Y9SgOvyxjWeIQicSYVkEJOBQOILgu4U5cK9E8FZEYQpcW00bgngqtJR/ZDwqjhynpOYr2vvGOlm1BZqMNUPW4D7Azm9/LGyHghBEsFshWaNoO9VwWyBNxDRMNjGblrOE5zlsm/WQH5dFlsCu5kCLPJjKawf2d/H0CQgKhBPE1Ry3hthdQx8+7a/hJ7yf
#SQ4t5E1mThecAOlRqtMRgS8LZA4kKU+rsz0lJlkxuuerdR8ZJ6ZCSB2cRQgHZg1cxxrrSKt14PEFhqsQgUtRBMdAuAdkROMwHgXHMBZw+on4HsEJIDaeBrqc5ys4wa1tQeYH4PAXXHF1UGDpsFopjUWAi0K41fFkKd3tJ/jPICyCcw4fwmfRqnjRkJG4l1KupKxkiEK4QFTvQxAoPAVWWYXxjM7zlK1LomYlA57n8d2eQyXjGbv3zULLbPyFqORFGAPGC4dU2B5LL/Gw4yZUKgJcL251YFpG+DuQyK4xwbne5Cj0+Hydk5i6yxDifBWHpJVdpCukK55fIPdjdWVtoRho3SqA
#UXBV5cXTrwIXFBwDoulasiGwnZ4D72NQbiO2og9BtqRwwZNGwCP6egL3HZ0Q9S/zRg9xq1jwAZRwMRMMDjZ+A+e/fPozHoOkFmKhKcHgLi7COFZs3dgMIXVUoNGKI/RnevoaNJ8Et5nAFT59iuQ9pTexTXH/23RbnvK7VXfCvv+avc4KvuTz0H1eqjuM1PRDmhJ1zC5vepwQQ4zlBI9x2h89iQXoXZaoB4baWPnynCBX4T5w9vRn5CPLYak+RtEBjJvPM7x4Pq7CIoc/w5ayMJH0msagA7nYpwc7HGueSH+eGQPUi022wLKfNy4zyRdTJu74nA2wBz7TM1GAdMFTXrGJ/vtj
#GQm+XI5QuOoXiWsOEhnAAyQI9Iw5GSt+VtPBS4nERxrowVJi4WXzTIXZ2B0fzZG+gEdx5Uhs+znzHIBePZwyZEsrV2qoafN9DCS4AvrpR2wOulNbN/J9BphKsR1mgzulugufCRaxOHn69PRnUuePZ6AUfEolgQwmRS7JFcy8+biWL4Tnybtj6dJWfh2cOxasF+duheugRF3nc8FYCmzVo57S6VDaBEow1N2m8DIXMx4vgKW4SLZg2bcbzbDVVQF0X0s7m2OaDiNXhs+uzgOseHgezgtTVVaM71pExTDaUtSnwPnsyjiVzQeiv4o2Aj8Hm5yl0vSRr4tsM91kcIrh8dx771pI
#qMYTOrdMrNOnz5uly4ZjMMyUHlWBBfLy6bMg+aRAw2MA3hiRwBk0PzRmAh67SJeZSEhIwEB41SxQXiXBCWyGPC5kmwOxM6h2jVii2l+/p+K+NnrwKE714Rm5t3DyJqTO3MNrLmcxPh1x/1Aqp/LckCm3JcFrbqyPJIgsfHM+25vDgwyel4UHpHH69t7Z8zVfdHjzYu6wfaoP70YeP6CV5Ac7x57Eyg6JD6etZ5gE6IJDkwcBel2ztsgKbW9IbaeificClnwGTGv5SBJcWcNS5N2GedXBSVsux4GoMsIB46vj5eC6bTeRjnkvH36J9ejTaBWbZ4uIHS8cz0FpjOhaKa7Zfb5k
#bIE6cK3LIqjRT0JYKd6mcITSpiUNl9SC3VLCWXEfBk4cEfjV9PpQ4/pMJaVreebSLGTwfyduQWM/ibob5v2690k4X0ciA3BuZ3otn8LK4Sov6HrGKXrED5WhYYBxbyu7KTJJntvB8MSUjJI3YNKVqP2nr+FwP/2aJMRDWiBvRAYslCSMvKhKAM5YIbLlkuy+2vI1TUJRbFYgCA4vebqWW8ryPIx4GjWCAdp8KmGSryl/SOcrkaXSMSjZVsom5aey2J2kkyqlc2SukTUOB0KCvzyCfqPDSmhBdmTwKfb0OZqFYhLkWYzHQYo2/b6prw6eOw/JWFJ76hZjwXodi61w7T8ML7MN
#jzO7wlvDVF+NfGp2xksVFhcRCelUfnNxeJznGMuDvpH6Ipo0HF3IprTKMI6JvcrikVy2XDosnq83sLvFnvzVHejFQY75+nnkHZvDJve9iQL5yUj+cA4uyKZP3IF68dPn4rGoKSsNCVdZAjwDenYaruD/lJ3spHpgg+jYMKIiiVycFMNOKFRlxnP4uzS7VedI+xqlHScAKZumKDxPYDEc3k2AiQbYnV3xU8Tip19h/qLja3uJilVQZMFp1jKKhDkhQcoZMTnSSt52+oWnHhP14tCrpO7FZ8r4LdqPe7HpUWNeZ42Z+vn9+GJ6N0cXNUVPDcaZkLGWgihy5NhTsmsbrlIfoxw6
#vGlc8HF6fHEezuD2BCSI9EmYlhQ2p+bBmKoC47HyjFQJGCsvRDMIBEHrleMZgoFMRT15BCYI+5II19oF7BE74Nibx1KGfHqGCPSh81jCoZPArJad23dWAlL4JgVhHlZHTZ4t2PJHPOepVwygxUlFoPVp1Id6zFS1jwD5QoeUUrApCB16waSkGD3Po++59Z4iwROal6gYg1m/CEGiAc0uSNWhTbJyYUVb48Mt7PlWMMA+tBR5lbzMUngOgBQRDctIO+yzDkxJ8sMIwIJ2fXiTbUrQJmcM3id0ENULW4JPJYfQr8eVI14yGpzXeuJG9IiDN6wr8eQE61gvurtndVD5ZcxC0XM7
#oJqK52DFlnAqqhD5MpeuABwIWsPT5yAthbL74kFOa912MLbfPoV+AHdnckR3VwsBgB9yINKOC6rVdFBRVhiIlKqwA4zw29sCLa8B7zW/Y5s4nDM3+U5BJauhHF6GDxnIQSep5AHCczgjVVGbchlaLyjsB8NeKSgP7m139HuNtw51x2vejXsvxexr8KbOF1qThWzWZeoIPhwOeluWJCiTFtaVkn4uQx/Pks0yW8XSC8sbrDBg5e5oY95QK3OvfNyuYYWPFIUEkg51EzRRqMyTCeo9uFjQyJ5+XS5TYOsqzlGHQeBsbKWuZeXbeZ73vN8Wegp3T3oMG8lHYNV/xesz6DQiGjOR
#MNN5XHtjzH6oLcakU2fYSyoZrlns4/G76w/Xr34KTuXZx3dphZsUermePUeLWmBJ0IDr/57T01pMGrPpC0MGYVWBfI9lsESNIH32LN5DjPEs3kfZUSw+hJUHi39ks1vO7r+3h1cpk8gdBhrLPAHY0SrUC00pVQR3rYpJS5+CSxk8iVvbfccW5SOvshTaEyKb4bWvIg9U9ltzBvWSaqJVK6ONZCAzajvicWG5s9z+lr75xkQwhWJxR7kPBbODMlPkhmOXBsH5x9QjR9ygAwH9B3aWaPoYmm+SBgeOf+j4w9aqH6aUpSQpgqtsxuNIBmshVCmIbl4GlcO011FgzkWvn5YvRZrh
#6znYdlLAf4leT5u9YO2QEhidQJ+iGmp4ma1scR0mSsu5EdmSxxgKteVVKIU/5iAiUJ2B6IYrBRCyABzjCEPN8WE6fUhmWaz1zyNpGX4Dr1W4JYqQx9VbQ71s12jBJVMvL0h0DF8PFXpO1Or32lDYgM/+DV8N/hj1Ov5PeBrZdR70I4IcJCO6MjyQn6FtmkAppK6HkSa2xhQgrWZwd+esij7rma8p9RoBAdbcGJqJPibbm+3xoqTMM9VexhCrdWX4hghswRBecm133IdUn0ywKQtBcgzlkeGrzYxTQCt1yx27G8cjL46YpKV9DcdBjV6AN/VHQ/bLHtwS3wGKs6IApsp/+Kcf
#XTFN9STwUcVwVWI0uemUryLHW4L+2Tzfo5576OYcmLKTWeCHRR1t/Wzz4PdAjNG+9u3JPnw172s9flz+OkucCTNbc++ZznIlXZ1gALVriCoYtAsY79fnyYX74K9dOWdXnqAwzgsrN7y5MD2Zu0dsDsGzRWkiMzUjQYi10phxnT+mT0sN+3ly09D2eF+8g/vsc896YjMQYLYSIGp82etVlkWgYMtBWylKHSBGuBnxHw6XORGmqtjcVeQLUWKwXfCKJcAVExw5rXRNU/2YYNkKwfgsVIFsj5MAgxfgeRUb9XWM94VENs7WWLUG4F4BH+Gz4nm/JgZouT3rNuFsx7lWXPoZ9yYE
#zvHlW/p4d2kowfgJQQxOoMoMnHK5qwcw/n0GD5cZCEmsngVzrR9ZGbG/EbaSe7Q9O6k93oqNGnMP1lNgm3Dhx0AJCFQO75ZdOaiCY2Oh1h0qhVYdSPi3wR/VDmzLIPUWbsEh7dn7sztDsUbRb/ffA9QY3rWnLOeRjiGri184Y8adb8mwCetYJwYqoPi+wDlZHCyBSSIWM/ee+yDX0jsduVAegOxHopv85IuTyRGt2ArgvALjlQDkFUtL+8mN6Z6nwkVv5LfScArE1wGX3317OC14bKtN2UefdQV6EHLHWyMDieFLGcjRGG/E1QfffRekaKeP9dmUWaYUOQOHuBAh5Yx9JCO3
#zqQwniGUMAZvUqxqk/a5S8bsk8MB5TivLmDfOTe9e2wHYIzwiF1lZc6O53M4MD2BfrClP1OpEdi1sOTRGivA4T6yPAeVj8qlXeHrmkoFsTKlxJkXI+6DymDUgWKNLNUrzpV/UBWiaOXM1OGBTfD3jACDSgVSXtewELreETom2WoWCrer1GM/6nxKfY85GGLbvfUSK76IMqykVyFqtyjz+frhDXtwlHsI8e2wzpIZT+U9SCIMzqSAX5b6TjYZIvjmx0M4ycGHRE78YphD7tp5aHQv8DDOoiWLF/Y5m9ZC5VHFZAr4Ol0iBlKIwB6EspYi/KaRKnBdwUI8fUbvmbOsg9/qPQ0q
#ntC8drJb4WEEqr33/3WZYBkQu7e0TA7xRyPo1s2vlXNPD6K5LSMdmupIPHou5EFMnJevwkWKpWkabjYuF+M5lQ0SWJKF/LFbiEilntJZbmnKCjoW2qFwE7I0Sa31TE3XzDKCi7GUmLh4u42wJxO3h3mJK+tcAxZh2GyZg+fl3VLecAUfVQs15xhKSO24DbpFikrMbEGTfoo0nUdCLWfF4+UOvq2ejfEinQdSw4SUcb4OPyUBjOmLw/OYAoKzGVn1O/lllH6sXGhEkGWMpTnJnn8V/qLitTzKR3SUXBsWbTdWmLvvHEKWsyG0VEIyMUmLf7IZifx6tXhcgkfOVm6OMbFWmRA/
#04AWoftm8N9T/6iQL0TTYZ/DX2dD7EEpGIf0PpzlF+lxXMD/WLn/HYvQOivWdf4KvQmbx1ansgQA6R8BlJW9W5yhWA0htiZBX5fPJP3v0ukqu/9hcH0/tCf3XqGd2Nb1dSYZtcKe9f04uL4fv8b6OpPsa33ffzu4wO+//Ror7M6yjyWCTryG995xzKP0ki3tmgR+pHx2MU/X+QxeDwtOQQyy1YGrGFnzhUoVIajuXAUvPWzIj9R84H73HdwFaSFkulvVfmDRCfatL+mJ6U/qmQWrXMilqEo0KHknwdOnVUoZIPfyqb2Et8+K5J+OzLmFr6WX0v0cck2qvUetHYxUu4ieJ5He
#/Go7rDtve+8M4NIAWCPSkdEynOq9nf3RuZbLkEwdImDgPCiGjeHacGCBMXSdIhR6B6vwIXP08J3Y2Kk6shqv4gpwmditSSgk5P5gfa/hPfJG0AM50QiINTD87W4SITO8S6h5nrA6c3efuza1T/Estu8k+6Vn88Zhtw/MpAaXr0H+3tvRauuH+HWY5ihqVIsND4nRm1oweoaGWVV27hLyiYLO/DrFr1KHpX2Ui0KVc1DVm/JqZ6uiIz1brFBqiuKdZN74rfVj0x5MbTD74s0/8kXEHM9a9RvCNOCRa2vrQrnyXjMgt7CV1bmGyvEWZm6SBCbrMg3VMhqogeu/Yosxo3PuXq5C
#u76GPxwqKffNv1De6ozlG+wnwdIXux45eOOPnqBZueAZOqvNFe9wZMdTZvjEdlAbe0Yx7jqMQMlLc7tLu9EsSefx6eS/ccVWKqHdC6WKiK7L4ugBmzgsHkEzh9XwWXVOC5ZsMvH0SdRp2VVFJ5lFexNuAPA6EzP8heniZPpreEC9FQvsloJtDrP7NM7CBeVeUhp9OlzfenCTPK3Hg3D8Iu29sBmOLiXjf7mxsoVR1I7KFNmKd9LT1GggIJs39JVXMhuMqHr6ophlWV5UBT6NiZNsUdrE8pEKdFReDGWXTUCVwcWrMoToCo9DhFgFGpTUZkNmikkpg5369JORbo26TooEIz9+
#nmKttbmdjbVQ1NvMviV7eFSYMjZUhYtsvQx7oREzZ7bcnAKT2DtT3jLxCNSSEarTapF4+GjJnjVGGyyPGgfadx7Rx1VF/HQFolknTFYJS6vCYjm6eKXxQv9Wl8U7BvXn6VNckGEjk6XJU4oCoNsCIw9xDJqSZIMEHIy97KouWrpcc6iyxuuDhbU88zCBvwkWRrRipytH7x2Ok+tsbtv4tOsheNvkXnvg6Bduch7mRZ80BbmSwuC8x1PbYBkyvdcj0N1UZ0ZPann1msl46GVIPXRyOYhRM+CKb+Qtiom2MvIqnFGCaVUMHbs/FgI9XMIsp6iTkChEzXDKo1vPxC6XDISCeIYJ
#eUmCTHUjshk2m0yDFYuXiAZ99Xu2yKgZIgU/5gE8P7DXoT5hj9KJSNV13dzV2BtfTjLHeN2y3VkGChjzAvv5MYFsdJbOxcPGGXjU7FDJi0saeKiOpDRbxk+fQVTGXioYHnt9nqU0QUtqQLwhY0vx77UgMsywptiRgcoD2NhKMlTdRzrN6267azH65pT5P9PbXMmvFgKdschjJwwO71IzUp32reoxGrQ9Ci6BxzHQWvX6namaoWQc0rMEjfUVquMtVbVnaetH5fC0WKmBiZVC4FvM0YPs2yiVw1DHq5iemPYfD4ypFSkJ39nDNZz+TKxdwSTw8yPSDSO6uKwcAqpEQhCY6sI0
#e5DX/3Bzj5anYsZUyQ21GHVeUDmzTtA6RHXHBCy0Y0cJOz93lwDcaxWnwvaxxzQkULV0PV6vS33Fk/TfhOK55ltttx2ep2UMb3kdlR2w7Q1EO0sX+Mq3HpC6VRR+ApxF9h1VTagRRjtocjBOyjkWRSOdoBOoTAqRxfTTaFvVxoVqrTWNsGhgMh5ZFWiluQSgk93z1MPo2rsD7xjwdk6lQay74BUFv/0eu7xiJtfsjr/TfCjZ5xJU0uM5fMCoyLWVjX5Whe8IELCqtojTy+0N1cZGLdH0IRC1pA3dzkTkyzVsPao1UkEKaA2TKolj/Y4uUz2WSVWST2JW2+rp6qVXE6gzaJot
#ZAlImZSf8rAohUyeCUsKApTs7uKip/+khdA5dUyZD+6GFzd1kBuC6pWbPhJmb/FUCp1lVczAfegOiXZ5nvWT4nVYbgrD4A1vAiCaDM6Vtx7V8a39c8yexO7wZDnnofXlmZEro+Kp24EITXwKOzqVvVddjNb9urraecdy6qGO9k0zFquL5l62zTnZX2Hv1M59BLDnpaOVwRbc5rthtTZvSp+7DK4hDLv94lyIcgtfNHeyALQBefTuDkWXfJ2TaveI/yZP6y485zxCX5Pxdj7Hf23u+zJSr4cFf4OS7xpf0vsSeylnQ7vmGyqyu2jjA2yUcvb/gmwfgmxrFnIeh33z0e6S6qsy
#09+nXKr4Cc10x457EXNrZCyCxDykeCljP0dwhnNxPpM0m1L3rOQq5Kl8BHstCB+idLgLW1CR1ZAyqX5E04Z+plZhZn4XuvdmjEKwuUujEO2kVG1FdgfTfx3Se5Id1aDfBHmdiPzdkfHsl02cCSbeZ33l8Mim/8hZTMYbCvU51CPJVKlr3KFN7elTKyalHSjRD01HXpkgYcs/yX5bDuTfr3h+83IX9E+lsevm5X6X0ABbL6PfA7/bTtv87/vd7Sqsa6cNN2PD9rjhJti/lQ1/m7JT4ZKwnovQMPa73SbU573bmBrwJgXuOecxO/vF1RcJoxwbYW0UzTJj6CDUvWyKh41Vwrvj
#rMfB1S69oONuVVqnDjkYBZZa1Idom6cuElxUNdWm5ItcoT9f8Jyv66gR8os6aySNmL2T3m1noZELGn4fbIFjb5bqa76Ab84z7FrqyEE3ngdVkO1EB83idleRFP0sNET8KkBoaBIkfJlQ+AWmLxeysfbTf+AhkVtCXudLigKWfwAeqaNPj1QLWRlaxJstqAk0RZQaEcLNY+rhOxqzabVnfTB1fAwpfLhpCzQbse4NdsLMhNNyE3O36D/NNhuGLcmobhXVTSDu/Sj9gAsz2mwgNaHNTVJl1LxkA5hn99kqliEbHVUHQxSoGQ4KOfQ/YlBcRL3WdI0t4IPr8I5HFLWQz1THntDF
#TkaIBPGUDSXU6x34DLLYmL1s9Ri0LMN2GXmkNYwi6PALYos12aliXY67FIHzLWHeww7697PpiRJy1AajbvI0ANRBjSMMEEarzU8UuiODfGq5pp5Yt7o3jhR9PNERmY9lJPhyiZdWGcZwMdZ5SxNssF11206xxQ7JUJlTJaO0K/GXsiqA1NmnwrJUqdvsk/s8qDOq9dbWqLo56xVeJcIeRA4zvsKqfpztm70GwboYbJicBugvQtDhHRlF0h3Q7U2dei/CVIbRze3ErT94ZMslWxfja2NbQBhVEjqZdVIcoOPwUsf6hXXEP9oGxeIeoBm18JxZq92ZvbM/LGO9QuXccw60fk+5
#7GHlKqGkflY2+TueUy5vcLYlVdoAVURkB66dVPBkyWQSRc51ULXKXMKKOzrldknxs1xem/h2idXbhVo0AvUylPjMTmB3RaSBrfAvpDUEyS+O2BOffvp/2KBacDw9vrHSX/6cq5StPFtmcOlRjgTck9jpdYYZL6j0qW57w2mMnYqM1MrsJT4ySJEXZMeM2OrpV53QiCVeNQrG45TF7C7EV5vGUiNxpGHCH5C+SqfUnxUiKx5Rk+NY5BKI7n7Uah7UgHz3w0F5PbxnIz3yuFxI9aDTIP2NYHegCSrSl0X2js2yzFENz4xWv2alykuhOfS8GOsgQ/vMnKaBfMXbNhvoVTVAmykU
#teJUYMYW5kwxCn2sO2Kn2OwuXjBVzLXV4qxK+8qCdZYueVQKXs9vm3KlkoDMfEfC72fY1A1gEFiS2GXNHeTbc4FdY0kHRzzlDAEcu6dP5bKYtNLDYFRGOottyc803nx79lErqKWFT4rGqBk8TtrO6GNDbDWLTfrSW18oSA5FCLNlRKkme/oM/6hYRjHU4B3sPGtW6IJFZUw54frt8q/44Ckwr6jsOSQwZiE95MahOKrmImY3ekkaEBQa8qSQsH+le3NWkPAEqO+qms6GpVIhBmdKcEmvtKKQrImozk21BJCAKltF5iXpRKkaRdvZfo6H0IeHRiiow8A8NVZvrPpVmFMW4yl6
#eEtp+o/umuTnWP0A/tEW6zCvZhWZES+1w5uXHilQXqpNez7ndPC+kl1y0ipxSbID/IC9ewT6oXURh8795ppez3ZHpa0XTJoo8ubBdRbzHb9pvvV+x0P2Kwm8JcZDXHbH56QtwYTa7TisMl1IGVL3I1aS7VBm3OusaiGzCLbVmVQlw7xO/6ncAaJOxqOmKFdZyqlhJPHVFWgiOfwEH8cxDL8n4wDGOGGpe5WtbcjBiXxqtPG4eXlYL6Uh2qUZOJhmy4Jez1gi8FgkWSkegpcCz7j0NrA0u8uCW1Dnw6gt9qlRsb4RdL1xaTCuhTUCRqko1UPEUuekGugz1RZDihWpxNdNqE7g
#JpfCOq0z/atc/qTMZf4h3un4OEGhXq2rLc91zmz3DpmoKxI/QQ65DDdUE8to24W3zAzGrZAkoNoeVtMYqy8U/rLb1nO8l3Y4KC1556MbjptgrHK4Bfou3fA8E3P2jiXZHZWSsbuCdPWsesJWoY4q3e8ouL54+fp9cHZ1c/729eXZ9T+4XCKDMGXjBwBMvNI1175N2cLpvWqFD+zTYDsMd3uLrQn7i5hsPTZllM12F4TdlvgfFm9nv2dzR0m6ugbUD6eH+OFa9j51eOf8iewCvBcqu4Dvn8wj92eY3vtC3U3wqzLn8wFi4zfrPdO5grlnEldwvyR1hzZkDGG3RthO0+PFQsWp
#9MZPvkbTFKoFChFZpAfuKlH3N26siTLR0dToqrjTqeixpFz4VXciXR90Epxm6zIBxYzh/6oIv0lAOzKhSH4VX3ELjJrlw0h2g1AIbadigmZ0jWDFnN8Y6CmcgjK/P3qhFaoKDd/5I0Z74SoE1tqhu0y1DrAuUamx/RrLduu6y7rBrd0V2UuCoSi5SOdxif+55DMROty5ddb+BSZrzGKeFStG2dYpWyX28gC+EqZRS2EE/JHSph+4PsftFQyKl612ZljUbINtj6seVA7sCpeDfBkg8M8qkiJiqpoHzrw38npDH09cJ+jdSeu/J16EHYmpm6zTFTw7B+hJBhc22+MR7YU4nm4N
#cLvTqn+9XvTxwKg3gEKv/EYwFNiuak+3mZCOK9ueDdo2tXVJGvarwOVa5N9laIsPKehPGCXylJdOlmSaUQKLDA9EXwk1PoozfPcyo3HOMfVvznWNvKPgLUALqgXI6Ay8/dQHGIYhCGjO0zUZN5iqaCk/DtGerIrgAZJlT8BG7zZ5WjN7Yfj2wxrAYqBKngjv2Amwg92T+/QnGSEhIyOCZhdfGnt4IoDcrNmUOfjmzcUkeIMl9zKpFviEeUgHTbMPfT2jdOBImIcfMcarmATX7B50vHfsPhSo7L0P47XU8W6uSQMhFJ9/RWy50/We9i+8QxpvP01jmNmz2Y+0XQvDXvDu52As
#hTedC8bs/pvR5e3bA8jHlG+ELIMlbcS6UyNVesNo7boZEA1X55GcQVzAO5uKKElHL2tUnqcg22fqIuzU0fcs/dka5lf90zZXb8EtdRFNschb9ouVN6piyPKboVbhp7z2bushGKtBtbPwfgrhTtHvUWziMaNAdFVR6zhFikoqyYAkGJxJIz9RifJlKmFYlRDWZvzKgb2oXZ41GqbHgFoBUsXMop4CGZc2LWIFLDDF6slJ8DrLi3mWbMpChv9rLNADD99isDyXzemwZbuUBUax0hsBR/pjJtZY+YsyOc7QhgGHJZeJ0GeLci5Zyyjb6GSo9qq8Knm1B3l2QrfONVDDTbNUOcup
#cu95Ji55Wg4wl/5aOhBpwCCnhXnQOx7uTXXQgf3QZ0sXJDEifXD4QbGflj/StqRJB5Qm+8uK+nhlqDRJJmabkPxrVf+V4CrEE5eiBwsEX/r0a0EZEqBroF6m2jOosMrbq8ObOCyKZWYc66KWme+wvXGE2hWPklA2x5LmD/OGHmIO236M4xQbhLFs48SiN/eLjOyXrMCzcM6Fo5uszgDKZ9ikqQip8m0m6OTXvxntlHqTwLrGNJm4M3oWW1aWi1o24JVlqHcl+gVjp6ENblUb3XNvOkTtQXYItvW91aY01n70JvTY1WxJ6f5pbKQOvjFKtasoKNSx1ZF4sQUrbL27qmCx33HC
#qJj4qxyp7rbhDbrl/H3leG3g/m6OF2U9GpS3B9Tg5WWbecC21CWtTpoNXRD93Swl9fN1uL16HQs9e+hhhnoWZKUXFSwWgx1ewsZFmcPqTxtiVkB+I7/mTDVTq1vFVSJrwAAhL25hxgdUsyiDHaEnzWyOKisqxrfCJohEudlIBb9VYcWdLyIX0J6/ahIIP1Tw8YcaD/dmvhLcEXTW3sh3IdrV2rv4VbaOpyoHOIw3K0BQx+NKlGQL7b1uowTc2kNHSJA3w/Wm3nwB0l5yx53XQfmSSv38pkgrUfoCpCXAz4myv1PUPfjAX4ms3NRX2sF1maCFy67YlMkh/mhYpKwEvWSRNMXr
#Adj+qdC9vLBwFd0h6PXBTHB41S95XHUA65qtKMG2zqDB5RxhT2yMjCVDTRFSPpbu2lGmdxjYRlF3Bl1vw7hsZDBUD+160QfHnUddbfozPjttv7rkrhrWQmmWmW6yIubRyn5q9OvuBGt2b9AYVxWZVOM9dQb4n1J3mFI+ILnXrGpouqobZ5n9pYy5MbhU6dmqxkFlMFwws/EWkkZk0gRDsMjUR896epYb2enSI4wPdJ0GiCl0iH9CMRKyCx+f6Fx0w/A7NcxfxgZhwdq8QOry6NnYMd2sZ+GTg7Eb2Kd+aP21NQ32s95qqq42Gxjh5921eHNf0yJiPVN1K2676Z30Qm5pw209
#RVe80P0EzKOkU2x0u4rjMqcaNKRg657JtmYYYbqhQNkBsnf7PdftnQcIaeu0bTbWbhX+7N4lDRhVS3OQ6yIwO71bhrU6xWNZGc0HVlJdlXHBrxyEcjY7QOm3La2AM+lCofraWbv5QbvUKxoTMSidJI1ON+hWJhygpaVsKl3xzXKHdmK6C5Ue2Ep81gDHlIDs4FjNMQ6elcaqFvFJWRSu1PzdyvfvhRUaVdbHY+HJCY72GQcXVJzXzgHONggHH33qw3cg6FrQB9ec9VLs6moHmvmUv/9KhBtGZRz1us08fOhnayowloKdet49NIxBDEvd214MI4LbalkwnUekK0IZLydLGOY4
#Oul2TWSiCusZVTcn9PQZ02Gv5mESmMvCVlRSeTUfCkYSfXcFDRAggz/k0lInQTXbutejrTus7Weg67vzNFt2V9USCdSCXXSNRvFI8zCQtpGQkG5NXMvpVudBq8rZLq0rH/cO/rbUsj2ojIj2D80yrAf1P6zfGhVED6r/t7+lauPrTZZzJ030jy1TYGUu3JNq4bDJdhwYo1QJhw9nB1NqjxJp82PswQs47CzZk2/EbpT3ssHbHxaA9ftwll+kx3EB/2PlrncsQjEu1rLnctW7TuW1LrI6KAe1S4D0jwCq3/Q1kvmyWeDC4ptHeL7LzuhVQFXz2xctTHFoFdloQXsU+yI5WjvY
#3rDUbt9S2/9DezRGv/xAhRZIiW4B82DyH20QfxyE2Abz/bc2ON9/OwzIzmqGNfWWs3vHJW638DUMoLtcNJfSCIpPWmVszQesrarycV0zUBtpTXuMcdBkXG39TJRYGdNR/CvVQ6KUbiGvuXYWNKp5svG1bF6NJoklT59TmQvbcTGb0CtmaL2qTS60O6oOaseP4xB0fTIH0gvh+kqZ9w/IoN3iX7QZ/+4Pv/s/UEsDBBQAAAAIAAAAnF2j/4CR+xkAAE5jAAAgAAAAQ29uZmlnL0xhbmd1YWdlcy9lbi1VUy9BcHBzLmpzb27VXdt24zaWfc9XYPIwXVmR1alyqpJKnmRJtpX2
#RWOpLuk3iIQktEmCIUjbql79ZfMwnzS/MOccALzYBKjKrDVrzVPZ5gaxicu5A/Xf//lf//yGsW+nicyjPU/zcf3Tt78wfAQPzwspsjg53PBUwF+/vZZRobTalqwBjwx0JnRUyLyUKkPktBC8FIxnMROxLNmDjIXS7FGWe1YWMk1lthuxiFMDPSIgr2KpvoXX/Qvf2XQ2Pp2dVTKJReFndjpjDtNP6IxrGTGApSoWCfTO8NWPvBDsVSx1pLJSZpWIv+sj8PbH9+9/fj09PX97/voHP4mpKkqecQ+D1uAZHHtQMoIx0lpq+L08gsgZED+XGc8iEZgllYmDh4RtzDLxqGnQy4JH
#9zgcPM/ZtlApq3vzElAqnmTxrJDZfYDF6oYhkv07M8h+QncikrkwXLYIJ2bHjcSl4Em5ByrnssyE1mEyBg10HLqfkIURHwOsx+ivX8HtBqB+PvS0v/+lKLTKeCK/CDsYWyFiM0Ab2FVI5MRMXyKKUvsIrHKFT4NDYjH9RMzDZqXARxfi2M9fFzzTCS9VYM82G6KF7ufiAPBrz0I9ntODSMIjYjFeFvCQ5QnPMtoy2Vct108gEvchIeYA/b3bp7BLChFxXQZ37Ofl++nnm4vl8rf3P33+fJREV7lMVOnpfLJoySlgAN+uH0WBo/BHJbSV4nHBtyX+rRRPpRHqO5GJgtMfZcp3
#one9fpJZrB71eLK4rDYh+UoUv2fABoH9VOdPeQJDhKAtDFlVWOkCw6WJev2a5bSXzXJ6DdJ5F5qp5ZQ5zJCwb6BMH3QpUhYlgmdVTqQUtEjlF7OyS6US9goaiYzlhZAZDHeSeFbUhSjhcVGK2E9zLXPf7sZHZoIqUM1mYCqN02Qnoxm8V7HIccmVHibXICP5Dpr6idzmuAigi5SwwscKtIGQD4LFvOQnuM+M2JMJaezV9YrBMEUiSaqEFydgPvBNInAefwVbIstUyTT02/TSx9b9dDr7KMXjgFFhIf1szUMaOmdYHCML6p9+U1UBkt5PwAE8U8jvBdvDAD0WssQ1A99v1zps
#xEem70UZ7YW1ujiL5U7CgmK5yIK0brdbsEuCO7FZ3qfv3g6LDrAUQRzgqAgQHxHahvBwBAoWZk8LXkR7awJGESlcxbo94N4Ncl4qmImzxbkq7PIN7F2EsrOFz1DEXYAkYNMmh1JGGhgWD2ipRYkUR5lp9U8rlcCQy0JMFWzkyPbhIVaDwUaZcl3BVF3AI99eaV7J1BasWdc44gXsamoYpAafdn+4wSUToEQgZlBBSx9kyH2p8tYa1IcsYqCxUphV6FIDBEfRw+pJxHdgecnyMF6ieRzS0whmFs0s2mNM0UPaoU6sdVvvBY81SNJBIXcjykdV3K9yMMbWoPBCth0hGUEZYT06
#QsAkw4QBrSxRPKZRq3L6Uee10ZfZ94H5I7Lo0EfO7NjxbSZwpgJi2AA64wEOTT+9mRUXOKMnJa+dhFcfMhDRhYZH7h1L4AbvTBn+HZr/yga3iKW8euSHwPLDp4MOpt6jFydBuICdXqL6gJkEPVBya5YUgkxZI2I0qCHZvwpheKYqy2BThZyrDQot+OLMuyP2SmmgBhqBsKjMyGg0hhPIwTQHakZzOeGsqxxJwopZLa57rRIwtkBnBeQaAkAR+bYCjAKOU6OpkE2OjXBmh9Y/Sc1JVaoUIDOz2YdkrIP7FIN9jPMjSkkzBwNScn1vdZYTKrj+twlK9R5mq/tDLiZ5gA0hfF4O
#PsMpSatMRrWHMWLDq/wIRbBWsQr5YI0HpNhM+fS8OokVSySa/Oixw/iwlEzKFNURsA3Z1DPxcKnSgFAAACOERwwI8HkU2G+wjvV+o1C7EA00VuHrt3JXFWbcqlKSUB0eF0tuAlZcGhifaaIiX+Bggt4P7id6x4iBHQ3TMsL9nT/y0lkUWxVVqME1zljI+TgHgbsBPz9o9zhQwP1wvPJCPcgYt9bWNeqYNTBezlTxk7rmeWj5cK95j4+M9uAPctc4zkdPzUpVGWhk8PmDcTeCsRrnteqVXTUgBg8m0GdcVxCS2HO+V5noY/N5o56CexsBYIBmYP8I+Bcka4a99hO5TWLW34BN
#jhqcv1eZ+IihzJCCeAD1Aibc+uPQCoGxwPWRV2D/cg2in6KktZ38KhOPIBtBjyVmLh1Qg9UPsnIjwOYfojxVBegVWgCLRWP9nfNUJgHNa5+HP4CEEK1wQjMAISXciY21DzZ+SRvT2Pcg5VFEWJU8SPg/KjBAJxR58JMlELMoj5g31NBUcJGbQqRoCyHPQhkbEbVPoSrQzBp0OOrFHoJrwUMyqyXTEchewaL7zsPqSux4dLBA613QyrAxQHKczNxHPEnaw7X6Who34tFHY2rcM+zBTFMqBH68MRFQ+YJYjWBEEvO4pgfuGuz/9jROphfXIpYcdOUhJDcAxyzGY66goADxj72Q
#uMCOzf4g00BXGzAZEutrzK5uJiD5wSZMO5M2gfUGgnhlQ/1XV9MAJYM1caJXU7CR2CdwrEXhG7Z2gxHYn1FSkbwHn4e1mlMwzMwh/hHTIapoUYzVRqwoMqQXWWRXv4jH9IDMXDBEQBNW8fwJDdvApFMT5mA+fa7lrhVFNW1woo1fTpmRSMK4pziRLFcaTedtcqh3sUnmHPsJy70qFeyn/OvoM9POF+TDpFJOiBHtZJCHavMPMN1tpBz07a5A5eQkD0aH0Ng0Qgr4dJZtyr+obAxm4Nj8GCBpnnuWBD1k+LW59Zeed0LqA635dEiTEIYZULC7FrDZBHXUostB53uelD9PZLFR
#RRYwCy2S/fwLq8EeFkXEYWGD84Xd0u6MOK4VkK+qiA4R7FIrV6oEtgxte4S3vTB0BtDcX1HQ6kypQGrJYVkLHBSwdQOMizn5b8JjtVfrUaRTLjR8zCqB9XIOK2fKtcwCk2bxzODYifuBXkDxHJ8QNjgNOFCsSExQFKdF5fb2b4ubi/P5x/ldKEiuyFU/B7vdJ1wdxqhBXXKw4EH1oOI+aXkWz7o/bERxJbN7EvCrCmTbXKObDbIiZMO7ZozaMWros1pxfRixU2dnNeL7ouJsc2C382vdmqyZ1Jk4XINREv0Nvi9WIQ1pwIzQrIb7YiGExWiWYOBG37MNZptxDLuDZIDj059+
#fnt6Pn3z5uzNdD5E4ftgp98PbekZrGlyy5az80BXDsUQ5o9nj0hBPZOZ0ITF4EjhqqjDybnIwOtSFXpaaAyqSrcHolIYs1cnV4IX2RXPdhVG5EHP4C4K8LTtfBvavogl+NoXIvZ8Mp2fwTYZux9CFm4kNn7J4R53lWG3M3A8P0pYim+maAUVh7mOeB74troBe/MLs22YbeRjUZiJlyA6jRfXXW/nicxpWgO91pD+Pm7qBK/5Uhdv5LtdAeITsza6POCG4xr9Nb7jX2TbW7uUcSyyKZj1fhIGwxD0C7O/3JK+BgPkAZZVVfjGwKKNdgcf6MsXGEDuGj0bj8sPVx/Ayhvjv8ur
#D6sAoyqpfD3Co6FdJy9hAZZ3HEtWvH0Y0C+MYCN2XWkZjdhSxZi/9ebdqWOWYDisMA1T05Bsb9e4tQzNSh0vUDLuCp76CTWQ/r7r54Flj5qDLKWzagOe0icJWvR0BavC361BMoKyU0ZgX/YFkSfO/XLTjZNs5E6K4tp4RrCRsk6Sr2Y2hZE6TItK78O8CMcIGCJ1jeGkk3IPggvTjNCkRSvcvYr5V1AA9J/hYUWyhuYnpKJiEI8PwkYNaOww5NsaKdTHIl5k2yPyZQ7rk8j2MQa8tibM1giRFwL6GnN9ajtPc1mEEk+Ew7yWQ3r3Cuin3eHZTPw4O38//+H8Z8zabBP55O/H
#AXyikZ4OyYKb39dTzHDBFwfkMKBYA/PKYvY7Ct81mEGaRQ5ei712t5iu4LAHYh5wtAHEapRf7RvznEw/DAQQXBsH0Rrtovb2wdVlCl4LhnzUGvQlvAL8PrLywAsM+DUG6HP8zVMj81oj3/l08g1LkIMywjQosA5012CZA3u6RiR46YSp09TPepaRnhTlCWFXZRWU/wgGBQBegHm1xYd6R+vLmeaRdf6fMVAJLwpCzymWMEH3K5UR/hZMMJuW4C4qy8e0H3axjXypI3kwQhh4j/9R6ZJMQptZE5SPBr4ppnAaxlvoVlBG+iLdXI7v1IEnd+JBJYGYHoGYQf0b+ytr/87eeN09
#jhWNSuUuaKZLTKUmCdUUgH/3RwWuJ/4ZpSasY24S6NrJkQ0v8VHDfSVhOY+v4Ks+gcLJwVQLRcN5qiuYPISzBu+TXRyXpDG0JSbCYvbo2pjQm3vfBU/404Gho9umhoby+mOADlXNeOPQxHL9cUi6rXJQxdvD5GxsfyIzJtCrQYWtG7O72wZNWwJhiADzXa2PPTvA+GDp6rIU46syHq/l/ToUJLDPPSk1eohxGtjKJqdH0ZPOh6+rTCyyARPPgIyFd7xBp21CGqsHfXbd29PX79/89HYy/oRB4EmeD2ZdHdBbb2DrtFqVg6LkZnPbWuQ6yIrR4E4oFeyEv8u8zooGWBCwyZ96
#K5ETyrtSsI/ELNaKP5WF3ZJ1MnE4EeutuFxRaVHAyqiD5Ij2rZW91DRiWGGwQzmh2SexYeblz0tRz6jSMQNp49haEj0U53FIbzXvJFw/OdvJX1gsthwUNdsU8KsoRuzT5O5mcXMBzgdGR01c2n4IT7SyQVNN0WqVJQfX0nxQTR5mBRNmJnxdJSCrtlv0wxTVovrqsi5InoQTd2e3nz0fRSm6Xa322+UqGOz9owKLEBPQzMaCwPJNqXTAW/V0IcpLkQTYAIARwpfBtJ0iFeqtLp95zdatlBFKbtKFppyjqUrxJJ+vT9+9rZOQR6VzTMFd3cKzZkEBb3hhSk0ISMy7b6ntvBHL
#hQILz2bMJerGV4UoJebK+gvcVksOnxay8YLFKKezJhR7VOIVzNhZAXIgaOgahEcIYzWaywywKrefSbLPNWURZlmoQgiNxD4aVZmAEj6mzNBCfcZVymXiEns0C/VKbyaJCoRpnzXVQS9Tbq0anSPmxBdrhNkYob+R4w7T8otdDHR4x1+4vaR1E+jSPPfpReVqs1Wxg2X6BV0eWAYcszg0FG6QnAczvFK66WM7S7Dag/qKdrJfcd6ZTLGrRqJZo5UCIsfVhBaC3CEjT22DmWuQ572L2sAG1Xr3bWGOrktLizZXs6BoxL+iSM9kzU2WJWDwZdJku9ZK+bT9lOcYrRvVMWWwgfiD
#XWSmgK83MdfigsXu8yewjaF3GOhwxReCWQsdmN1av+dYtKZryf5JgtrFytDrA8O6n/4RqootHyiWthjfLjBPbXUsmOClSb23tEg7uaxT/LIIRowsOVu9oLGcqBESpsCvt7pnL0sxEDBu1ksL7UtRmBpR8pk3tO9AjD7WzYaK02yON+y7+5RcHbdw0sN5q02OuiXEchnRcYYAHZAyUTVwaKmF8UQwOcVqdYQbUG5d3BYMx5ySjZF9gSlNzZNKsyoDfjCTdmOGKaZgT4To0XOfVXDfGaPC1GW1z2ZySmyVJxjiQfOBqmEFail6bw+xR0OsU0GpyS4MBPeeiXVvvPO5+MdtahOC
#xxayYcFzzkNxOQvwCK5nB1lBysvshEo6yIIYmYp3K8ioZWj+SAIfs/UMMBClTxJbLx4jPye0qHjFRX31mH0yWbKOFyCsHoh4Bg73vbDODb3TRrzs4oAFeQBhgjXqEuu1wcEIfNtaYLIq5BrWCF9pivFhSguzxNq29iswfVOktwQvJS8xmQJCe7UXSQIuz+rqu5bjM1M4N646RG7ZQVUs4VUW7WFFw0tfv56JTaJ42fV5HMsRJrzIaXqUMNoRr7Sg4TOk0QHZwgod++oWx+vph0XAAUIvh2IwrxDoqzJaUh0paDDCY5CdHGcQrlR09CDrMvfGXIQVSlF/akIuyJZ7Tl4gBKsS
#bmGuk1AtPr0LkcxB+/kSRBkIjBYv/6IxY15iML95xxkvxqzxrHXj1lElkihK2GYvFvGHzC7TjjubcqwnjKvI5olA6WN0gM45Y3XM1Mo291bUjgXlK/CwkSq0dwaNGzs4NO6LBg0MN5Ww8dwUuZHCyXMBBtyCxJjGywbl9P+D8VrEqPPKg12zATVKX+bgrMYH4gFYtYZqaVvAK0xNYvHCK6cBoLHsDJ2PLx7RifZrtQZxftwsmxZWVHgPTiPmpFQndeUf/oB/0KY5zRlsDRRujdX2fPZoup1QQk9eZXR8DlbPpiWRUQ7VZTGMb7HkkGQeyNme7/5dVZg8CJV+0WN25T+0b0/J
#4DqeZHGhZMyoghttBmlaEylzmDNTZAc5MfWAZps7oWnrwlALUf0pLkAQ01iK66u/Hgg/myqjP1tbaqICHaOS6Jh4dSI3BS/6jmA5g5YSfDMy5QMU7bkgex7OY/y0QS9FA4VP7VHnwgYS0ESrj+2GSJJzOP4kNo2HNOwfW3/Ie21CkuMRP4xyF23LxEkRx2sEo3gv3NtGIJYKVe32pFifmz+9tga1cyHguyrDirEQe+PF1TFj18LjRpunXdHy3CNExQ9WBLWpKU5mb85f/3z60/j2en5jrZSpQN3rJ3e5ZIhmRs8EDpUA0MZD99XGlYjXQjtVGebxXNrwmSfZroYWRbc+F/4w
#Bd/b8AwUyyCQIZLZT+qnSbB6xRI/c9AXtuQuU5iCrXc8rmhzFwmeJGpnet7Pp/PZu/PxZPVhtZxO3LUDgf10QKiPEzx6PiQ9hHpcbcwFogFMQVEQdcf52jX9iwQkSqD0gIgRyBcHJ4QLC+qXJxjIEizxaowtjPtGlI90IuT5MdvV5Hr14eZifjWfru9ubxbT1VRhBs1mF+n0xApDMIEQhk1EmpMWBuxRfhbpaJsj3pa0o5gJXmwOL5m+//HNu+vF9O72ZLWe3C1u1vO7m8l6cXszvl4thjYTQMKrEwF9UZb+rRQcv9vx1Xo2Xk4vsAipCJ1gbTK4BAwPGvnmLW20s62Oncrz
#pAosONfLeeI3XRoimUCDBSOcRtnTuZ1RZz7Nzmmrdzr0PTR4bcZD588tn9AB9Bvjf7uLEGpeWLRqo43IrLNp+xPq9dY1cc8lj6+5Dq452qEG/RmWkfcKBISZQEnn5CawrLs6Urx4F6MdqqGSFDeiwVIUBzKrsC5J6VQFDPGg7zIn/4JXg9SEjHwrjjpKaL1wbICD+Cg2YP0cM8Ve2mfyaXPEPjYwTzySUuiRUf0mgWGOBtlAkamRsYLnf8PVkvkkkih4srenfKQVEz9CgNtgibHnrAHXvjCm9eJjaGPoeo1BUD2YPatXRdPmSIXjxBWKgUaaj2wGm7ZY0gTS9+g1Hq0x6XzC
#1LxkmDuhXZ8D7O/FoTlaTaX0jaY3t2e0bg2ww368oodNk8Vmgx0x5IS22+vIQTc3B/EekiXe0FNS6Tjs1diUqIHjBYollhoLfY5RtPObD8th5gYWZtw+AUR1bC8km98IcVfDHG+JYGTjeGukxyztxGZad0UNGPV3Yieppi1YD0jmOjCMK/DlO00C5n1u8UUL3x3A+Q8/vnv/7scfzIaf5DlYe+EbC69Eph6U2eys1cBX5Udo6+8KqkdpJX0okMBEtsdXUHliq+75Yo41igXIhUiPry6ujYAI5hKvLpiF0SFxG3z3aij7vLNh4RVWFNmyJkmBHutWfjCOsgnLuTiOLNnjntRb
#u7XUTU6mx/W8XE4WjYA/wvucLFoKIWw9A9rEMFsnsFCJUdEnM+/qXKjWYjV1nAdiN/CWGmpOS4TP9VlOKIFMOMcelJBYladtuEbWuvd5neMAWUo+UlJYxJvDKuP5VupAHrzDnhofzd4Y/tZ4HjHXV9fQprtaGFlH/cxt8n9l7IoPbqUFGbuCAduINa18GV8S2qbOAdqDHCcTdYSDSseHqnSD9WfI+Gxxu2oHAnpZz7k+TPFKvCBPRDED80TZRYoSsMCLCECzoNrBCt+8Kp2iNOYBvqJ7RryhgkG1oUvhgAvF3oI3wwGIHKUHAv3aMvXMWIC4Akuqwowv+E6evfxbleZUyBCe
#wRbMSwZmCZRMlY96xffI3Y9I1neaYq71WcVai9ZyegmGCp7NnDXaatCgMyRcS9ZqWl+D4ptXLA6GtnvbFlZaFe3RokhFqmx8xtZs4YFEthdJ7jSpYJRS9HwJ7u3Bux6ROV1nNHDjoxXRLmq0b+6RdecqXNFGvxMA/SQ8h73oIVtQIm/Q+oTXkB71phPhNViewLNRm1yHR2768hJ5APG1cuHFgSm3cFbjfbl+U/lt0RTHxEsgnRUMemcLgjhz+9gIz36GFKWaFaGaKmjeoLzb5nZ+3RxExl7/oPhXMO7mrUx4TnCNR2eHGRqYl2KDaVJEvzLxxGGPuyC1uepO6iGBc5zVCJ0e
#YSv2jV6f7OklYpXREaFfXO1WczXo4xnVUV+TrLCGgvcOmA7FQqz2UiTxJJDjJ3rQl0GCieTnZuvd/+zcmes3Fi1dGyRlbqJtw/+v1P1g1AJ6cRjvYD0aQKfUunvPRatDVdzDC8MiswZ5irrw4m3MqoKqsreMFe72CPEkikjqevFIe82wUQBS0LVC6NAPCob0cBnwci99ri3Qf+FI1gu7Nhyxst/d6NvROy/CCMZ/Oz0fG0eruVRryH/7CJvPf7rOgnAPYhLLmb4vqHe2oqXZ8uBanA5X4A+jy2v+aLtfGeP+WLbM4X3lfO4imeYa2DoVj/yffXtNdAarCfzyMf7bkWfQCP0k
#/w0I0IB1WnjLpQBIIs1NdhM+GLVTsJhg6ydm6zdnJm0biH9SX67as4YP8WqLWpsatrr8pLn0bPD/YWgTNlnxwVs6iYLNoDtwuJShU8dgogmmkoHSvZzRG2Ej95D85l/f/A9QSwMEFAAAAAgAAACcXXeqhMrkAAAAsgIAACYAAABDb25maWcvTGFuZ3VhZ2VzL2VuLVVTL0NhdGVnb3JpZXMuanNvbm2QwW7CMAyG732KiAOnPQE3JgGaRsUkQDu7rTUiSlo5Kayq+u44IjUb8jH+vt+R/yEzZvZF9gplv6z8bGEGnvBsCwXW/JygmZvIGY5vMbPvfcCL4ifwFANQyNF1ewQq
#T1oiGiYq/EmyJL78UBI8FOHbuqq5+WNbQUDFTdwkQXIH8OcCSElMRNR34gVIWjuCRF7bGle/bd0QassjNsIl9Yl90QBVedN57YqJc0MP5VlQ23Jl4Eot9gdKYAMX634UOYHXZtcIoSPUrp+6FUWyeVcHG7hI/at/WEK7cFI7e8yjlo3ZHVBLAwQUAAAACAAAAJxdUNNeHRIaAACPZAAAIgAAAENvbmZpZy9MYW5ndWFnZXMvZW4tVVMvQ2hyb21lLmpzb27FPNty3LaS7/kKJA9ru0pW4uyb9iElS3KiE1vysWS7UsepLc4QIzHiELO8SJ6Typftw37S/sL2DWCDAGfk5FTt
#g60h2N1oNBp9A8D//e//+f0rY765rvraviza483moljbb47MNx+r5sWLU7uoXdF/c4BAb2zXFTf2pft8eYcQlz9P20+KZmlrfCe/Ju9/sR2+xD+TNxcOX8D/B5qdq2GzcW1/0tqidy1CSIvpb61ZSnOEcrnpK9dQN/4nvb+yfV81Nx3BESVpiF9fFff8Fv/GiLeWBcM/0nfHQ0+DoL/p69fVzW2P7/lHCnBatCRW+hu9fl00NwPIibD97yyE5+Fq2/V2bUq7Koa6T4d41rYsz/dNsait6Z3poNl0AnNo3ta26OBFuzXFTVE1h7GYT2rXET/84+Arns5mOF/TjLlmVd3ge342
#S244yIFdO1f31SaBHtoCJ3BEOvsc0+bnhLYGU7Qj6IT2O9uBLsHQlncDgUuDWXBLHlCR9/Ctvak6FJtrzVVfQI+IlZA5dcthbZue2cBpjxpUd8j1y+GG+6AhFGYxqPG+djek7/Q3tB4v3ED6xj94hn5ya3tdLH6yRWlp/rGBceiVXxwfbb2EZ9SL1A4g5NWw6D3wL25ozRL0pUHg0j10xn7e2LayYANM1Znfhg6ZXtkHAKuWd50pHort1yO1951t/z6AAEUWH2+r5a0ZoNWUzmzdYB6Kpkduis2m3prlLei77aDhh5jIla3tEqngQliTKL09OybME8G8djEi24qToW1hCrCB
#dJsfDT1nwC/BCrUemB5mQWFBblq7EcNKMjrlxUko5qkAPIuRG2D+bV0s7a2rZcbOmh7gB3k5ggu5N660L3vWKOkAm+bglAL/fYCpARF1JEOysK0FLQClLG0ZTMNI6QSm1a3BrAwb6ZFbJh3GYKrDN0UzFPXY4xb1CISwsiD2qEMkBfP3zq7dfVFHCgzNRtq5SwXnFXQHjNZjVh7zQMoHitZFmtcigg34JC3GCMIz8pyByeqjedtaGGUXEE5gEY06zOYVWszYlIdUQmUEEKtIFQSJQwmI3KUowTG+UZqyGzIdg8frEv4SZMXi1ahgJOX+toCuwXR2xcqOojYrsKBrB6YDlX3K
#1+uiw3VaIkFoua/c0AVVyg/ao+xj5cGSGUceSnpVA6LpK7CH2hiCZnSmHcYxXzb19rzpehC+LU9u7fJu4T6TaWiQs1v3YCr/OuYvi6nYHAmg/auWNAlKcEs2VAA0duAaeA/Gt6NQIHR1BeqxvJ3YFG4kng4PDyew6bSP4AH0GsMIXpUe6iKYp/j9qe2WbbUJfk89ZqDh6bz06+X8NIC8dkUJ1uG8KVEcHMxIWzKO1/YGbFgwB/x4NHn9brR1SvL/UM2/mqtHKWhCj133+BgDsoMAc6V69W2/GgikzYKXBkyv18pqRbapdM2T3jSW9BTmWs9ITHyMh5UNZJAL18+MHd6YaPyk
#hzJ4YeGuAa18QEXEJ1TG0sEc7OyDQ/2Ithj56wdb3HWRgecmiT75dTDYHOWmEFmrDiz6uEHb9XVxZw+oZQmivoWhtYb+8/5HphlGVjXwc60CNO5trytIwNIlRSCxP2CsR7qEHPBur9AnUotsdmzetevPAOctahBgsFM6ngiLZ2PdprYp7X0Wfp6r3YY+ZouMPVnVLzD2urO3bXVfLLfMJf00/2aKMsOWvM6EAjAvHrdoSnO8AzsdE84qTybIty5obh3EUTt5OT6njs8hKC/6obVZkDyne5DyDAJSYC5RvFPb46LgSWDF6wnRT8tuDNWjRwQhLtGNTkiQ0lHpQCJ7NNyH5n1D
#wOQ6GNI8VMD0AIE60NqKDw3m4+HWNmzudDZyAFlZz4gNGLfWii8ORpvcUmSmdvhiZjh4MY0w65CDnBDj1G5qt41MKTdhkmni6ofAepO5B05b1xPJpq3B6ISXl6zPIC2UyEItMseRvg5MmDClaNcu8HEyS0FjRXnfJLi4nsz1pDefBCzdxupsYezSz93K7cLNR/cCYQhkF3Zdv6cAQhaYiiay8DNZKqXLDjz0rkEW7Y0NmPyUR5TiWZBKVEzTIO+k3jFWTqhcB7M1lkK4+GGeKof/LEeJKihvIX7oIzqy/FqpsGwQ4DHEirY/+wxNLQ9XmkhLfRLu34O9dEvbdWONgXyT1+EK
#Oior4CYW0jvwSvZB1JS7wIZkDSRKrlCiuoSs3ZfDAgLgDzFtfMyvsFvwYT5LxmLPqMr4lKngUPsH0DIQ1OtiwSVbeT5SIKDXt64NEPyoAd627jfgJUDIswY5hZATJ0RqvdPSMtaHCrMpOuwbZ+E39tPw5hxiM5hp+AeRl1lvzaq1llzzoTmn6PMJBeFgpjn87cERoDavhvrAbLiAuQSlrcD+YZzHBr5bo1EuhS0qfUpRueo7U9p7W7sNGj/oBXSOKhSgEhC7oAIA0NdqdD+7VfW6au50bRpCB6D7s3u+qsbaRbBQrHljpU3L4njM7jI5/4QEJoztsAzl7hPv8CSyoSC36m7H
#hOUAPNpyB9SdtZu53og6WKfQ07fvPa263oeU2kdmFrzxY6igj2nXwd2061nIdP9BAGHJUYuOidUWBUGcN6C+N2BlOu0L6i2qzYleyNQK8c6maDHV4fiUH3TaWW+vers5Af3sxbXDo/n9uz+MW5nfX/yhAMnUAfqMMUUOJsY07mjEz5hQxM6Z0ANeNetia3pIgmBprB3pfUzarWEpUT6BUrkalmgneTLoDRgiaYR15+0job6zC+f6H21jW85Ar7CmHMUF6Ha4d7taUei2wvIm+g7EPUyovbP/NVStLVUFUGDRkrTy1gd6nVW1Yt3P0Sxh0KQbSmyoCsl7JBLJ8cLEyYM5fFpg
#5v0ZsqPqpnleNc/mZcaaVjO18SEHL1YywriiiMbYz3Y5EAeYiyw9hFlsyStQKDvPw8eibSiQiybuoepvTXg1i0zbRTlUebFjJOBVqpXYtPdNcV9UNRZ3gjaAJWLrVNQwKDfUJUXPEHrdE6YtZVA8LxTsYSQTJkXPFMD8aHtFZvBQNGUPt1VtMYtryBOA4ynXVYOrCitI0OeyACmChUdVGitpqEsUI3XY8aHRccTbEzRiqAIGXS0mHrg+0WEBfVjkqHdLEZofaDQiH/39Pw4Io+SRMNYMwSaXQ83BOpA3RVBzQkYw+xn6wW6JEjjuFfDSkQTCA+3QAhVM/GaUU9TkFegFZpT/
#6RrSDRwdr1yzgldBC/Zh4yZMjN89hgDkjQDUcS7FQYOrucBX8qud6NfQ013HCQf+EgmjdLR//3oXjXdg0LZhO03sNZk0aMc5+mLCtHRf0eCRrvzawULYFT5ujMXfxi0peypF0wrvDkW0R6iF4mQvinv0WohOfw+k8QJsJBX88K9v9I52TE+y+zQKkmt9UurL1/4U9JjBhgR2Nq9FVPGbk9jMb+m+VHu30nZy61xnvbtOMPyL/aiThNUTCP5a6ES71hAIuzXuAs8Rp31n3AROGFM70rOsBewZ3tDuKTqbqmmkugELfYtmcJ4/DtiutxsLU7XecJBCvc5XaCVoOYwIeflhTPVF
#4vfvzpu+dbxkKwlGfHSkSj7jBAhjawg70OVGcTvGFiCUjVQpDRjSHuzqL1JUbjkrpMKTkOEwR/bNKC2RHBkN5yGvAhbquN3DpSXLVplqE6NJX8teal5I4uHJo/DPI67lo3dQHXfmhoK1nsMKPcaYcFCRrPh3K1nA3TEDj1AxqeSFZBjd0NPumVjHIE9KcjDHlBRkSfmcd0zTQZqwJx0giAzFW+D2OhI8dFXOyWNPgWYH1o4y0BQe8ymWrN5mPI6GuAJbNncARei9gikPqTs+HCWvL1x/JRL2uzZe4rHlYHEFavJ8lAOahIEX3x7noXBrqeEAnH9qKK5dhf748Wii/RBC9hV0
#80rq1UFTMeJZubp2D8qbqaIfIk65BwfN9ccvpvZcEGN6F1ik+lIOacNvlsWP1V2oRnyouopj1Ado3bGJlSjjsF4X7Xa6MDdYpo6K5/sXKMWomCdEK1US2J2959bRtHC/n4BeUkV2Sb1tK4Q+piICazovLFR+tYehjOQ8/qPOkO1AfAUuMUUmZ5qhgJAv+yZ/5jKGSQMzeX/eQKxVlXKYzeuetIrxNq+mg46wVF3vWs8yiipO6MDClqCxnxoOGvVKEJljKS9wceECA9g+j6E4AJzE5DEnmDNzqVAUM2z7mCePMZxPqFAoG1oR5bzrvXD8A62cFI/UyPpbXNVAUaD3oYbI/Dpd
#SKZ0YBlQxhAkUrUU45dQ9qCoig8RiHed+i4i50MFnOzTqqjdzfVkB30SVKVqwXBhIc5TSuIDTyux749yArIJjSv9LWeeevNap6cZ5Mf6aobe76MTqljxLJN9mqeggc8yiBHG+32QHigWHctUHsb1JKL27flAEbTlfKUW1D+45ddx9kXpHmhlK6UyTxsXRcnPZgJ2rhWqPqakA8VOlRUPTVQ8xKKlFPuoWCgVmajGN9P/XbXZ2PIMgs8qrjeEWB9mqcWjVOS2/HjBfnSMehAKK1Q/ved9E6wLRklBWJbj9gIMYmd1YQ+rurgRMVvhFlXMLh5r+Iv8Arn1IzkeFz0VGdTkcoNK
#46axvUQDqVcINN/C3wqPak4V5zpHiWdKac6oTz4kkVQB+iSdokUcuyqPgs7qxQxb82slw9OXrpYx1BeL868ZfQiCuOgXhaq87YmzQ2VtOgLDoqHyZrgCMOVQ2bp/DZPpAY1H8YolgyynlxvLdZNEOUOIRS98NStdiNPqZLBYbUQgKNid3X7hUk8rmI/oo3tkJxMBzHgEowuE0va+wZP8GGzo2uAQWidlwkNxRHyNQ+5hQDJ349qt2tsM+97h+WAO6xFlvxzal9T/5khUHQZg+nSRj9tCAFbJGdul4KTUriDEXBdvqg6rEkrzGOZbuZPyQHVHKruvi0zkTIHrYUqd/w/zKdRO
#0hsuKZIqv/ljFpMaI3KxKDp/lFifMk7O4I21rqUv5uEh+nDUTgRU+cqebDhXzbIeSut9lyXOZsfJuVJI+WW08zPJ0Sb/zgSjj5MW23T+nbP1Efpo53ko7PhIRUicaPQ5G2mrvrfNs9mxppY07ijQj2KkOWo7vLKdvRWlyfDvMUFcP0Z0/Dup80ZnMJViJMcRKsJPyqi4w7R2ZbViB8BQShdB/CuJM7Z06lSqLxnp8O+JXsng9ukVt8wnOfF8jclS1D8n0nJVbZp+n6h7bRoLd4p2xllFmVnLe3rXtkn6T2koD5mKcZ/KjhO1W2VVPKEqhVFMgSY3pp0/2nkgdqjiwDYQ4xOc
#at/06per67M3qiQA43wy6qAcUwDq5J5Hs5dyP55JnGSW+PfIpFfK8siXPgxgtKzYJ9CvILhbSKFnehktj6YupXE3viHBGffpogx43K87MpgOvx/T4Tz2RCYRgd2iGWkE0UTYWQnlzxX6eIcbZpGmJ3Gym0r53mYOHoa2GVQ8Q72q+MoQN8zOPNU25qIcLnyUY7TTzdoyPOzqC/w6F8ZjGXGhfx5Lp6VUAZ5HvHAaVSp2e3D80eeUST6q/XhMzagcCN/FaowuzKZ4sp+uj6L9aHu8i5QY6fG2NdZCTQ36hGl4fCvM3FeFYSJiXyj2HuMWisTTfiHN6oe9k0l2sp1chpylMTu1
#WTL6pLHaO56YjOzh6jEzJf9ONW99Trdagwj5XoO9R5UOm5/inYBEA8EBJ7f7OErNkBqZRLv6BHdfLBKmySVk09V9vcf1u7/eeQe5GJ2U0t3LkX7UVrq7qeYgqiGHmyN0qYuPzNFMR5OiD3rIVSNJeX6ytb4FD6lmM7PphGMTv5rc52Bzd+G43C1LTR4SMDq84lPIbfpeMjeyhfIzgTlrPIj8UhDHNZ25SW+XUODBRgd3lBks3EqgSydFIykb3h1pbLztfGjGTbn4cpEXVqXO9KK86FKFC1sMsu0nSSeJx6fcPN8sMj49gNM+FixoemUZ+7xba0qKORYicrjRmXY/ccFyxFsy
#4Zw6fmJiYUFDvPpFyuqRp9slvj0+hDuGMfMLe9f1j3nMUH+foitvnKURfQ/g2ECKsrKP6TvghZ6nyPt6VpEcMl3qvY/erjd4AO/AFFQWp5CXTpI8+NKnnHXgQymkXHRA+BBjMQjTSTWlCxVWeNXD705Eh43GD1Hgr1d0tenC9ZnNOsib0NIggOzOFb0aq/6Sx6R2lcveowpWipt1xA4NVi4JhhnAtC6JwLLc5BLiiJsUd56bKvMRlJSbaLNnwk58cC1X2NNo85z40qPfaJzycOyv1suxruTq3yg7zin9Ny18rqK6lg/O2IbPf3MK6j9zcZilkmTM/gVDJ1ZJby37u2VXUQD4
#pw1ZuG/it4h7g8+YOULSuPE3TeiWUTB7/HWMYHc+Vv1tuB+hkiG9BXjeVLgXUv2TtCIODON3xseJeSw1sPS0ZzngXQbwRhpNzbtsfbhSfTGGmtSnP0YYffOHodaupA/DWFK3kgv8bMzGC5RrupOgt7Kji4Oh+IrEDj81nxpfJ3ILEBoHM6ZYqk8lhOocbhI2/uC89Cs1SF9Md0O/GYKJk3sn472QVvYbhtbKJ2gEhL3lFS4bLWIFnxa6xrPXyMGbatm6zq1wnxyo/GCu5Wq/jy5AryqIBeITgIcZLq5tu66aon40IxIF+qDb4/+QtODk9crR4E08iH+e11XDR/rRYwjSoTlr
#qDv/gQC6HSu1lygMksQn7kmqebJy5NhEce9guRdmXZXP/c29FW+hRFN2c7be9NvL9n2DsZoP+U6mtSOLUHiQf7IJWERivZEyvlyUy1JaMwiwJlAGAvM6JnPh2BsgO6dFX4RQI62/y4kOLF+JWyD7XAJWRBIjtjdD178EzWvHax6aHuUZfrN4jV9kws9KMHRES7abkdxPYOfQIh035YeiHjLCw6gwIurPoCAahcSEiNO3waNuNu5LDPckVzpvSvtZAvykPfBe+I1qMFjNsLZttUSvAZ09/e7AvDjA+fz+Wa676MZw6Cxt/StdEcNyp6hTRp6TP1++kgyaL2KYJ8lV3ifmaVYG
#L5750w9+HYZaT8+Xep9oDwJkMqP7bgfHISTdye/0AvEcu9/vZ3esWOaZfREzG/jzDAfXH+/zPZ78yCG4kCeBPtJ8wpPtLYtv/oC6xB4V7UcmiIm/0pXiXT40mu8Tse+ETa7OPTSByAGd1p7Mq4QW6AbAWs3144PvcKgIu6F4O8Qt+bhrjuDxegE2wA1yY+YeL/iBr13iXUcJj8g3M99RFzj/WPqndxTafPqE96RgCZ1evjk+v6DHZ3M9x+OgMejihK71zgTF9M7wzchJlJ5iZ3dYlrsuph+a0/iTdWgRq2awdBKWLonFCBI/vHLtUvLvs/JmDKyo3YTbYSo8QLA8cjaiH2ZI
#6Hqj+UgOENmvqztCWyFpPqWh7oj1P5iLy2vz7uzk8s2bs4vTs9OvvQiBCfApVOcdFng/IBQR/LeZaNa/lVlGpPHIrdbUl5Pjm0FpVSQaYZKW/K1j1zzZENMnNqkKxUEnPcv2EKv+364uLw418VH3rmAA9XhLanyRHiCZor4ZMDPSNykTbD4pTQ6VgOLDHRyPZs54yClcjjvespslWyRN3vVuE+7eN8GrqZBGtXqh+RNjLLcZEninZ4ov54q3G5vBVc5Y53DkTAg66sjf+yw/tq65ASfQy72yl+ORIrqbgxLiMiNGHzC1SPA5OawSL9Y8p/uMkhHgu/+Q3T8fXodbQEa57fjQ
#+sgTCHld9MvbnZzIRetwwI4wosoSwL3YIdrgg7VwxfmmgvW5q79TkASGU4A4cmtc85wDYo4O/dd+zPlpl+3nPUTse/vSQH+yP1HoKfdK9BHdKAUfaWKilwjAtSbHaNT9MV7GwC0b5YwmlyvR2tzzW180SVbdVVNsulvX+xVb9Fp57lObEvYd7yyISLB1roEkDnNdyJI6w5u63Z/phNcRSRUyPcztmBZdNTYvncOPvkZdi+ROIEGpHWQ6tA/mr9F7TxRENP1ATOFFHE6s+nmj7ivO5X0OyfcJou4vHM2SLf14UDZ66CGhCl37wXb0+SbIswqmMEJskAafqC0h9KcdK78/Ne6H
#5VRGLVfNUI6fQa3sqOes1fXn7/ZTDSf1MkTD5Tg6HCHDXmyT5THTeUgJd/TKWRL3Bp57xtJ58J/t9tTyleQc3QKPHhb0EZrqn3pIqLSlIB7tdlPE9M9VFGHsngQewh3eCuFxsF2fjkIWG9H3Wf2UfiU+LtDGRJ7oKfJFn/cGxcqe0ScgcBnNyp5k1LewZPEDQVyWodj69evntXwfk0dUeN/BV0HZBNMrsof2c7EUVyVfzxCiYUki7/mbJczUyK1UpQo+H8Hf2RhDcvqIQIPfBrxpaF5tQFTL1J/uCmkaKE1dLSsplAv1GQbk1muSC8x163v7YSe56ZmkxWQudo6D1l7pVEAw
#FiOf8HlBPqXd+cOgbBF9gQy3Z6OPwTpIJ3oIKCraKaQDBusCJYQ3kpe+SHrqjA5yJhYYyC6Qd2/ihsatVkACU37IR5fI0onPZ2gTWj4D6reQeiUHzGDBPq4oEKOckE/wyYcW1Xk9sDzE3MRVjgL3YZb6TgOaPHKunxouMWGeeISf3PjU4PqGn9/DT1yK8PPfp3H5YDFUAQd1So5tYhG02SL3hzITF4igfIBMnCEePivqLtQHwsn46JYapGg+1L1whg8Erae31MYbahQV4jU15nty68Bf4lFEw4lUTuH8BKuOdpHNEPRNX0iCIyFFJ70BMkdw/ChSIOrdev9Bvgbz5whf30b3
#3Hd+aCYRNR25kFNV6oJZInCqnRML3x8u5Esp/XQ3Vm6ipcKb6cV/CeAv0WVJpcS1BL+I+zGoVcqO8/LaiT0KWTwoO6Gquald+KQBBlVyuv2rP776P1BLAwQUAAAACAAAAJxdqcXRPFIjAAAszQAAJAAAAENvbmZpZy9MYW5ndWFnZXMvZW4tVVMvRmVhdHVyZXMuanNvbuU9y5LkOG73+Qq6DpM94ez27kyMD3Orfs1UbFV3uatm2o7YizLFzKRLKWn1qOpcx36ZD/4k/4IB8CFKIikqK3snNxyx9nSlSBAEQBAEAfB///t//usbxi7e86RpK15f/MTwb/jlE98Xj/yyLLvf
#4NfrZMUz+EF9Zs2OswTasLrka7ERPGVPotnR7wvsvGBlUiV73vDqYqmhwIfscM+/NAaSyLes5hlfNwABAV5Q27/JLhdeNO5hHNlPFDkrNhKZpmAV4be08EpqlrB1sd8n0AORwqEyUTev2K81YPuWb5I2axbsRVGxYi+a7xBOW8tJpvKrhI+9njEbSbufkz20iyHwv6+KLwwasiRP5R/Ql7PXySRJtzQGECNLQqj8cjuFxi+37OO7GwSQiXWCxK6nxoYu4/HeVCBo/BOvm6Lit4XIG+eoshnwqz7UDd/DBKgDK6mHe2DqQ5R39elh8VbUySrj98AikMzq4MRBNWKNbrVkTZWs
#H3CIb1mTVFtONE0tStwXRXYvSimZAlYFbwilVMKqbWCpSLZ5UTdizdKkQdHMlBwv2WeRp8VTzd5VFQjjJ14WFcJZsgQaPIrmwAA6zA7AAI1fZkmbr3cGvWUPO5KaPVDiFbtqQHRBsmsp0jhqs0saRpjmDcr7jVhXRV1sQNJXRduwQ9FWIPyPYs0JUFsnW4S0wS8sqZBJGturvBYpr5asLQE2zHafHNiKs1VWrB8AmTZvRMaKEueYZAECIEKgjnLos4IpsSJ/xYieG6mmcFXWwFiQRcFrWOQF/G/PNbnlwEAYnlRsW/EDwMG5ACnrXfHE/nyxT3KYBkA/yAkW1TbJxV9JsF/9
#+cIjYVIikJ+GjUQT/0Q6QL8CiYxovctnSxYhgkA0MgRjFi6uJQBKj+fAs7tkX2b8rl3tRV1j49CK0J0WIFttU+wTHK02fVEN121dAnOKFngmQPD9S+RJZJleH7BldPAIIwvsgonciNodX7cVrAPgfVOUJdKhk1yNH9tUxb5DMcmyA8p5SkpigGBf9jcgKiAi2aEW9Sv2Oaly6PMTLBZAuOJpu4YOFhXKqmj00oVtRsDiyUAmzapfvMYVwGClvRdV3bA7sd01iyV72glYtrQ8apbzJ5Db7AnXFO6hMNuar4s8rc9M+I9gP3tBpOtTxUWU78Ir5lmSN1pCchs6ckrO5XTXbrcA
#lLbH4J4iyhoXvUDGfwuwqRvwBPjdkCbeVUW73SHjlMhPbzLS5EH+56gL8uKgth5ULoSTXBAKoJIqka+zNsUFsCPpycQDZ3nRgNGkNvolQhZIHvin3lAK2EEq6Ax2XdWSRq9pfyEWlxV/hFkYYsLERF43sACTxpBTTxmNhDOTcJs9S40qERCnjiQI8cep6p/D8IDuPwZRl+B+sBkeFF2tgZWVReOAadqTGKesvtXrPodGj3GAhjLa+6jUuzTIQWhhgHVRpWA9gU1TA9GW7J4ne0mLuww22FeTnNdI9QdCAGYNhBk9C4CfsTFgXHy8LmTbO16hyRbHykx1ggUme4GEIivM78ka
#fpzaw9Fgg5W9MWA1LkwjIw0Unh8k0yRU3HhpkerRzkwX+ImkJdZLppB8zKb5tKzEY+iSnPcA5ebwliz9oNRgQ3ZzYLJpB1ubsLFiQi6CPrCF5ro2jUpeiSK1TLfaPpAsrDnb5tuZSVA8wVwCE9/bLyGTMDyq5KFeV5znwMNpcwZPLnJ7Q8A7GuWBSQBzRCIzw7K6LJoMrUJ1ZlQHHDXmbrCr4sdNm7MNGDu1PNcqro4Rmt4I4qfk2+7jeof39iCMHtPkwG95/QDnoTtNOCfXBpqoo3Iqe9OZewtmA2oP+D9YBlWzbhsnF5UrR3oUokHS2r8G3uTKzUDHA7CvccEuzIg+NnWG
#+6xRzUTcJ+EI0o2MoMCQbqEHUa97u2QHAg+d0tU4BKXVIch+mSUHOIMWjfR1iT2oJuXiATVGGosEp7cazkwhxjItbieNgxA4/J1Ahn4R6UiArtYeNwo2nloBevTg2kNA9VxIKEpAvQfOS9t46Cb+BJttmcDOq6QMNA8niqd0wEsLaYcbRTyC4Fu1gK6f3EfRoicWdyT7x5J1JB8I7jTourTNu3TLL9PwrgrHt/GZLudP9YbTgdryVyG42E32ManIizF2DPThwdCgcvDWxIUHkuXm7gPhwxChM9MxcUiHqOjSOUezxL/NH42oS6xeG2XlvdDR0mXrNX2pgDtQN8odXZ/QHY5L
#tOAz7DOu5lKaqjbPaYuSlks3HkhKlaRC3wKo5VJWxbai03pF/ieWbDZ0gfYKr75qI423uyLn7FrkD3LXg/NMsiVCYivaBGn1HfI1/qokCv858Czc8uolHo4sQvSkcwVCnCePiciIXlJt0lKH/2mNOCmHx5HZJXvHQfIL3ix4LmF7U5QiK8KGUgdMt467CBj1M3diC7ZqRda8BLG6vAKBqEGNJTl8p9upXPkZ0QdPTnz4J6ii6txMoABdXLwPNPczeNzJxcVPHE/XUdauahrHwX4nZA/w62VZPPEK6Kb5QMe0OkG3dZ0nJVC3QfNYElUfA8lBxNYJejaSCtQAfS2TujGSC0oi
#PxCg1AKEqiTlGW/M9kTu6cYY4W9AAB7Qd/C20Da2UsU1M1sjmuVAWxIwZW+DTWRheGay5WNXyIgetp32NqkeLpG6vLp7XONN3l2TVG79cCtvCHAJK2+V3DRq7EHa3L61mxA5oKw00+4ur94nKzgww/gGLnAXKNrCVkPA23Kp7ye0eReBgYxq0TcnHhbcdmDnzqvHm8ssA0GwQMAUCICv94hbBGGAhweI8yz826egQqAYlG2y5/+ilmjF0fM+7fyznTd+IHolGce/FVSkI19wBZ3ZuouhimsNxvTzr8dAbxdrkX5Avqu84WBuNVNX/YbcwuoQz2NXd8lLxFjaungDVmGUgtmk
#a7IszQ3mvn6JrVcApizKFj497WCeMuhFRTmhTq4QVI738LjOLLjTVlp4mi6mhXv42eXs1w+RykBC/ZpTBWShYQMH+FxdoEotQ8qM1vie561yKAFB0QKCPWukMkYxWxFQfciCyvkVDa1TII3t+Bcw7AgnecSSZtwJJtC3C4fhcGWWrHmI+tRgCDJLDqhLxgTvFBecbx4FqrKG70sMx6MwAu98cBizP3mIb2M7Qf4prP0UP/EMQtTXQRTYGMyLYr/HoIzU70SrukYYKyNDx/IhzcLqaqe9cVHAjJW4QxsIusB+D1xO0lRJ3LL7sSg5yqEMgNFXcWaU3gX3uWxhA145SBJyvs1k
#R+DqYxoNr+DAQvD6PkhoFtCCydDkZ8tMDKy+yNDZVJ5RTezL58tPH64+/PwTMx5SiuqR8JDl++SB44l2l1QY1gaW3AZv9PpwukMJBVScoWTNo/xYvub1D4tXFCyvkJETCn1QQePJclXZ9s9caau6SPBYiNJCwlPzLsF9l+2LFbqvVCAvUAHjcXXkxe2biPvQ/ug9eHXs9FyG1HwihRl7LJKj+xxiNO6pVznsWXu/rUxahQiZo3GHmh62SlT7+lLgCJbLDXsmVLlXJ2wLGw+cgplYYzjNfyCQZL0u2hyvtZpEZNI1Ars9np5haeWdwKzJJSKmbnGOnu94WR8NyntnMxei05WO
#J6jQ6sYG7ImvtFPqW+1mGwqa/B57PTMEC8fgNmukAeEZwFxPUY8uDFMHhOJsCeydBIl2yDk7R6Mp2594WM8czS6/ujkWT/e2UlRc8ic2iNjhqO9dJMWKnn1gj4A5kLYZru5oNMMu8GgwMa7xKWBeE+AzX/0m+NP3ThZ9LBuxF3/lA2KBttkX1UEm0eDySDunrQbnDrKRKQfD7pYfczAQnXvb2oasnSsqWpxSuWTeQ6cHpn3LClj06lPxQSZ/boDnioOBIophIps7UGMKhpNXSmn98K8/+u7baf/uJAJamnWMEdQq8koDYotfQBliWmP8lXt/ZQ0HcISquQY7MyX9TIKNzYBn
#AoxZ7HMAh4QJm/lFKVpSPln7s9W2c1oZSOfn7D6Gw8cycBaPKLLmKrhxXl7ZNwxHhtEEgSxNuALibt17YoIkOrJta06DOTMOR1LJtVdHdvVzPAzAGYywg0Uzk/E/F8UWfpVdwzkrvaaLuheD0EB7aZ9bZh9wTF5ekdMfczbEUt7GKVPRMjeW7KkSclNW4QxrkCC8ptugyPXyd3uGPQZyZwh1X6Q8O3MB8lA7Qn48PaPFp9/fJT23CbBunvBQlyOVBfX16giKMZBn+MSEvfNUSggJ23kzekCZCAYPekQzVvZzMfRD0fAySeexVHU6kqmqt5eteo1bC/+8+TgiRwQnR32ieal7
#9ripshqS6uEGNJyTlwqPFNogxYFe6NroJxVOpa7pAJJE1dhQvSU4OCARcNSxvgOSmZRpGcaiR0ktjbFTGJG042B4+MHl4SOvmjeYfvqluUEvmIu6WBllneG2tDbHrj/+QWatflFOx7o5ZFNmky7GgVR2wCMQPaj61kRgsHm1pxicnUhTnuN5T+gcErIrcXNUKUL1gsGBGM7IysmH15hmnD/2RohLLolC1sNYJJ5n8CHRItMTAIpjdJcCvClAm1yu1zzjEWEe7/IdGh2MKrLwit1WfC0o8/3FHgFR4qCG9N0Er7U/adyz46mKnyUfiDrVdx4FpRbx1qtWUNDe2WPAGPEaZo92
#Ev4tHbywO64bhOhjKubdUDgw6G3vZMOa7lgajVhrcMkDqLj9TmL9cPgTP4T9grIZw3bsgR9WRVJ1eSvsxY9f4A+xaabYqJxL8vRlgUxFkhVbk3wNuxG5QfX9AXSr5d53h6MgBuxH1oi9VPMJq4qnuOum4DzCvJpPgonTZxAVx5b1od1j/mRox4ImmCJNFTBUZOLU7uLq4rR+AqNrKYkfvuNK7PhyHd/lCVVmCaLxRE0pZrecjh/sedSSlcgwaB0DG6G7AkUeTbrfoewoigqrcgxkKWS32AxQL2YugfM29svVsItzxcPHSzoTBomoMxyGbmxalHoATZ9YEjuB4Qr/GsSmRYZw
#5WztgcOEP3LqE8vdg4mPRdcUSBXwLhPJdLhVRv9JsNxWSaVQZNwmVVXBeI8v8upg1TbNZLBlb0E4RrF8yxYHd7CbwvEA/x/2GwyJbEyrZDvksUJ3mq3qithCR42NULcWPwjyEOokIcaOxVOQ13uZfOJpjOIM7pNVfZVfZg38wy9BYN3YBU/64g0Mo22XjlVZ888IKcia2dB6WCNlfphEmzjzw6kQ19w4AuAI9x/jcP/x1LgfAXCE+/d/iEP++z+cGvtjIPbQv0/qh1VSXWZim1/zjXtLo68wEDXVmifD1i5F+NocH5b2GWmnvC8ajFx6NcPATPTFvGKWurfuREmlmmCrYW8L
#mSVseHuRSQzRUKaMWtCnNW0+xWYqVYSmKVeidxBvdoiDQnJmwYyQ8IAKwEg7yZCE+4BmUh5tjDXqbq7UKNOZ4HG9HSpf3f0WX/QtnntImwZv4LC1tWmggKABacCNl5wkAabze8hgI0QTCWIUgY0C4k0Q+n0oQMPHkoAi0TL8fBpqdPDOiiaviy8RFJnE5xm4SBOifngU/Mm/SBfYhGGbhbHyPAhNxghNwtK+uwSz0Khik5yATACRrumS58Z8QkvpUcBpsksH9ypOS3U0atYaiTnqYwY9vIYhtjZgPFDcp+N0yz2nhe5YTG0G4Ni3M6oqpWFQSHQLGHriTPa0np3s+tIuHz0I
#HIw4RUdMZCTQsA7c5gEJM35lL/acNywvnr4L69xJcY6Adhb3NJbkr6lo89wtcxbZglLfjR8h7hhhB9O943kdLiynGjJqadVhBWY9sHXGk9x2UQX52gNl1FEvoXcDkleztpTg6xLDrckbnXF50cr3JQCpDjKBZ8ng7+agKVDx9WGNRRmEPOgRevgRAMqEH3UB8bZ4yrMCg402RZbG5CLOI4Pb+zkHgt8VEgXHxXKM0rhT/sFQ9veg4Ew/U3pUN6SXgx0O11DOSdgti1reEVhgzP2YUWO4hAmDpyJfNGjQI8vIywlWM4Z5QGusmKQKV+J9/JcGqELWvi50kmzQhS9j6IsaE3bO
#Qm+4QvZkfZ8pInkPIFkvXI+AmezyWLY5brxUDudcNA1J/cG6bfkW9rBwnf8UW+CTELKYPnqO1MjeG2Qjbzhj6s9WfIM3VPowCrJR9+BYUoKyBeRaSjtJaZZ9R8m6KHKu9x6sfkFpYKbaJ16zwHm7xLswzPEhuEZec9mAgg82bYZSRPpHZ8NM6yELazm3yAjfQL+I2N5xbxdT3yd1E1IwmqcbrBEyut2wOPjeasB2PCtrnRKlmIAQgGqKuru2STFbZkW1RmjR61t2GbXTUH3zh1eso6ONA7ERh5GLYs2rJhH43EHdokYAG5KUgMz5oCh0KjcG21VW5FvAABZBIy/Tphnonrxr
#w3C39G8MvfYu/rwWDb35UGEVkHf5ujqUk3fQ0Oea+tg7jcxX4x0EJxMLI9bS4V23Jb6YARq45xbqGwDyCrq2xh2NNgiZ7+rGdBh2jbX7V0KRzDR1ayjTSpYhMUNbI1tQxAbPQIK8VG8r8ajnRE9tZBVP0oNurutidHB0viAKldUI/XQ9R5eoVfx/RAWrmXxx597MAhHKuIkB5JJIjB+qctAZebo6fODNU1E9TN1Nyj5MdWK57GWqTGDdoUmvpFMuB4CRXaQHXCOowmOkC9ACoTAkS704+6QtKdXBOEb5YJ0k2EUb0GmgWcTm3HIL4uc0kTM0h4F+qZuBTk/0JBbv8hS9BH4n
#0QJakCNhoesci86/6w4zsoTtMy5uFU6DzzPQ+wwOmMrPW+F+8lImefYCksggRgNFDHw5xjpRfpy/tNA3o1pxa65MXew4GRtHviPnXC3HAOGnklADoVXSqTWfcIHYuePQczD8GnbHSxQTTuXFQjEgC2zLZGNZjGxh0plkNRHtrfGZoH32E2IqtgikAI2owQRkvCNsG9KrSHcNppCaiWOgrUzeHC+pzABsO/gjlTSpLU9As2v3qzwRMlxIcG9oT18KQtMeIEwxmbDtTQRPHknJKXk4BtGeSLwp9iuRc3P39ZR4orfkJ3ygDtuPrmnw3ENlJ8gHXpti0bTVq7rQvgs8bb5YyCq/
#jd1bZgL2kPAM7pzhzc1XmaN8AgndMLr49bxZjvs/c55qlrju3reewolvIicoDTPVCPdfAPiVOEsrd2K+2lDkQ5y8joBTi2zP4fj3Fduvy9CvI8ZnwtTJyUWw9Wut0w8Y5u7kKX0JzpOs2a+qb/MeDnpsGMqe3f+DxXdKLn2dpfb35dR5rSjDJjzsXHpUJB1lyOBcE2Vycq8rfOawAP2fYVh+5G5ANqW1FokjCbN9JVp0f4LiVBkryioGxYn31s+dy/PGHN/rxRJ9SmaeQ/g5RMfSeKemsjmY9LHvnXz+cUj77kuZFRWv7gtvpQGKFOk/Td0967SjRzUxZ0UBoonS+pfp85Ph
#JxbYPiD7wS0Fy4M6epRu35wWefJS3b45Ff5jcD0ROCmN3SFHJ6CzuWE+LakN2FMR2wXwH5DcH3NObvnTUltDPRWxHfD+YWiNmvdPOUgLdnv3xR0IROqZyrpZN/FoOj1gT/mlOZSTL0/XsXBeMVew8Y7yXmL6qyAU9MFn6E2DycNGsGlrneFfqyetWSXqh2lv6ry5j52n8/oH/GRRgEYM/oVyed/TnbRbcxGHVcqvCsGRITTqHVG6G4uOCpeM0heuXng6nptSS9dr6JQ3CcaEp+bpGEqPoSghuiDEBBy6W5MCLbd5PPXrKKCe8PvY+mu+k+Fd8RMeszS+74idv0SO3uMjvXrW
#lpnwK0TCK8U2aywYTYVLZLQFdqFcbTGDi7rscg9KzVZFs2MtPflu9nRVkIX0UJ48iq1kXpnk8nl1JjAq8SmX+eIqI4D3r0l7huVo1MGAExGrk0ToYvn66nKAfMhcnUFob3zfNJ6KqGEsR4ISrpmlqjoRCbwTdj99J3vqIr5xRHzFPieUhP2TTjU3xfTYv+H9ln6cGCvlKs60ZSrfXGzzRlAYM1U1wCARHTICmkFL6tSCt6I5j5pBMLhZAsQLZV+nYHjnAKHj+P0zVqau3CFXkuWqxXFcN51nMj6CHUeCDnLEwDyeKSO05vNFXZbdV0lel0nF83U4JK6xGjJO77FN2VNpoKtV
#4mFpmUMUkiD2+LwAxxefqdoyVkXAvZZi1rDu+RPAisgjDmLsihEI9wjkCbv6uah9mQtZPHritUfTTOVD1JgOMY/oAxgUtNEH5GEBRRaiMFEZig3GQm84z1RyH6+WjNclXwuKXjqCLZGTcz65GNfVz6gwABfHfkVNzy/vLm+dHNPRy1tlJdDGgE881BSyqUo/HRYYsKWfD5xgoN579EZCGmfFCf19oTTARlQ1ZjXTCxO4IWNxm7zIX5qTg8JElfwGOPKI08ioMNkJINXc4EzDUlBaxKNWem8j7CZmL+PVxtN3RBIfR0dHhqOKU/ncZWUD6EgEe3Kg5qzkoG2KTxwDL4PS0AWk
#KatAh/rq8WUcFwbo0nOeTolQwOo+qftxiwp8F3HeHyCRj8+gFauHst++wzOn2FLRLYtOqfLNdMTqDZl0j03IGGUkI6vXO562GRpTCpJ8fVPXexq9NYaxjaBs5Bhg3CdphncQAi36BIGdRRiaJfDH89Qh5scD84v6bJgudUent0oKe3iPonNAB7zZVUW7NbH9TII4WrC1EEqlbSSODiX9gR9FAhPetpiArQH+BbRYTwfqD1387UAYlUBL2NJvgRpVB8jL6NvKeoSOqoJLVbtkayznB5CWKHBGYhWC3UJY8e6ZlrMQb6tY3DxuujbnmSD8m3QcIKf08gy7HlTJ9elaZ/VOVqzS
#4sY7rUd+gQI0HG6eU0aXc8+OBq5vp2QJVx1hWphbdjLE4Gdbd5d6EfWGtJeNHos+mLEicj0U2sVmDlnc9XhmU9cvFbPQcgsHrmXcwWEQfQERuY2rZZvo2H4VZ/4thfGDiYxrOBCYKZ/H7qm7GnQxvQxmabZ1sYdzGvmATUkNyhqQscbGY6m00pJl4gHL4eWiKSoKQNhTtgHZ+zQkyIWNoVPV9vN8RUWOMEy5QnNejXFZ7UHMDuxNhbs1DHTN8+KxYL8leUPl6MnI1PHtlqVJkgxWFv9S0gPeS1OBcpzJYD1hpZ79lrWNQVfeoTLs5SyRRszxNXSJtEbYgqJTLNSYsI2/hLab
#pmtLlZtxeSl1myUlkY0mkBc60QYncRb62mmOHCObQZPkGIAxZskMuL31+x6Dy2V9fCr57Vqy1AYj2azM9UHy4Cv24eM9+/Tuzcebm3cf3r57+08eKrtgjXMRx16uj2BXhZ3f3VXcUX6urvfpHV3Hwg56ujqgx7u6xogd54P8If24+k865vvZ88NbVshGC3XhMXTsT7HIAeF0PDoaeJBJcyYdZpUD0nG8umlrsQ7wib4fy6J+59Nx5xi4QcZEzjLMkz6Q+ey4TFN1MRuM4oFmaL7sUW+om0LMzO5F1kw8k9MrvJWM4ZEh8laWhFmyt8W6xSLA9bIrq7BkNNslu5Wvu0kn32/A
#+qJDh6jSQyn6YhYmSTsa4DfA7YWFl0GGN+tX3znIMBzOm0tN1ccGI5Fc+Ujqz6Ofh/NgkBHCowV7JY/FV/m1WGGdjMDaVU0RaCYbD/OrJtPcrMUcgOZZgTFlv9WydkIPIulYxcfO17uso7EaX8PBNnpJd5n3RegujkoIyDvPpngOdzyQTsCZIeS5XDlmjn6OxGAz4sYdHGhDtiJ9fw71+wBOQHQFcC6tZ0zET+LA2K7Dvp7frSzfMpXd3adJ2XVykVif41WzetAbzoKiUVFysmLEUr2+p57swzOcPNzDEbPf11RBo0cMeG4nd3dYkRuzoncAB88AqpoRdIU3wCrD6h8UxVLG
#FGGepojL4zPdy+/g8fZ18fd1lTzy19AiXAx7hS1QaKg9W1VAXAD+4vJqyd5giYBCbXmRl6oEZvDkk364RENkT+h+aJbsA8eL1U/8Kalwa71PsgdpkNx+OAtvglXWgahjEyWA+4icE/UeepQ3r7yEWBCo+fA8RF2ShDUk7mTpuWD4g/TPBuvt3T2IctiQkNliGZ8qoXxxUyRdFudRrbqC6nhzswQZeiA/G0HSD3Ofl9B4KeKMrPA1DgRVDLr0mCfBKk18h/UWii9O/qnxtc7WTUN6XbWhwiiMau48cWKdqkfJeP4oqiKnN0goQyvZcLyM1bW/Shk1p1+PFXUhnV7oxxx5KeFf
#VNN7N0KyN44s5FKzRS0/8lRGNcqiUrxM0DNLpezUNr/DCln7ZL0TGOL2kUIXZckRTllGVi2c2woW0ueiegCcEM8le4c3DmUlauVNfgd7jTwh0ttj+FzVVEyyl+LOlH1v60Cw8bBPQEDalazM9L6orkXexomK7kQ8lt2CYjNuP6h6CrwCiZJfbN6mouLrRkbTaGh4oSGL9nPp5qaaHIbTpkaq4XB3NSRLE/2mGtzIBuwWZBCjqRjyF3nawkBU/6dRPdBqwXpGWxC0ePaGqBRmdahnDNsd/XsigLYjuQ6vOVa3qd9jzIyT8zJglgJbM9lW125TP/ZrDQc9F7UXFmVBdPCi3Q4m
#GjcaQUc0cK+vjAtwdvXHAk9ACJIeS2fEUj6A3FzCS1BTdEdPSP8xaV3W47t5LIkgiqo2NUMs9XXwKcWTAtmDgJ8rq/Ox/t1lljIYLL74j+YmUkSDjqT9ztk50lVMOjs2wSCA4e9OZ6rVeJllAK1+A1vZtvD4Cwk5aMguVSkq3VoW2dardursph90NJAG90gyOI3qXlmpuTXDqqKltI/XamCv1CsumyEIQYBm5uelwM+VcAchjGaPLQnwV5qvkGWisnIHKFBwAJBApOq5m9lTp4kFpM7L2Ih06iPofO17N2uEDLb8O9M5wyGPpDNN7Hei8zeK1he/ip9xtXQ68yL07FzwuTn7
#PI3F4k1jXbWk5hmFkrCyKiirMFEPgA6O1P3i9OwjBQfRgfIBn+7DUxgW98XcV7vy5W9J1vZCH81hopuS+qGT786dYDVSv6hnbCW5LPeDPEzelUVDZ0wnpUyum26lQ8LUUXR640FPaYVvktsHzA6cPtJaZZQLVe70T1hhEntVRSOTndCxVSYl+Skx3KrqnVIW1zypQLBX8gfAoZTXcAvzOiLFR6aDc0CHDIa2VHCI/b0cHX7WO5ilnNvTk3ZsVNraGEDFZ2U6//80ZIf4uRAdHrxC3HfLavfqjVNK7/sPlEy8Aawls382Xrd1U9DbaChLkp0y8Uc9pOZ7PWVi6Y6fZxm9xuLk
#j+upm/HLNvRwRs9I6nU17wS5ngWyXvTRN0Ld+0r0t5sZN4CquPGwgsaxyxuy0LOBHlbsCqzjqWqkWBUNTYGgSr61qNyW6nID0SqzLh5xgjGOQkIYNGaqoLjZ4q/wc3EzLKXTL/biKfQywsTAuw91d3JGVbJ6Lcnk5I+veJyjntaRbLMFwGaYqvKUuoaaYJWnbqUuZuVklLdCoqxS6qs/N+qpq4HJ4l9But/cHEn5UIWtk9N+PFgc9cc1NWPo7yppGMuBUUW2IA8yUF5kcDupr4JZSpHn5vEgfeztDOW5ZNflh9u8FLKG0sQAU6S2J6FxHtmdrX3n1esF+uvXWroO7N7GCnWT
#Tp/4r1UtFCcBP+IjWX0HQVMcKaZzK71MWcfDClUX+F+3WDpKQl0on4a7mV3R6KL7w9nWKsdzYf7tNr47P89tUQt/nojl2AATVLV8zn46cJWYnTTgYPOZNQ4Ha5RDx2/wuNySM53j037OI92abg+dzyHnNmNh4LgXU49/LnWuSNCpVPsHBsO+qFt8qqqWb9/oK3Rs9J37TWsXahOC5Hh1GJYZvnxkMBrydvjcr37dd483jphanDdyJl45Gz66q9/YHUIY9hs9eGvetx31dAuA5RD6zfdG4l3nt1loB8hiwiHk47IprKUepFaHGQuu12m0NAVFhX0yNhHHonM4mZAfaIl5+FKi
#NqLLm9RbYpHLI7C8ODunc7b9QpPikDkG2VLgdh5fGM+WW+bGDteLnn/S7Sy8oP/2JQldXt/87Zv/A1BLAwQUAAAACAAAAJxdiw7fTYQCAABFBAAABwAAAExJQ0VOU0VdUktv4jAQvvtXjHpqpQiqHnszxBRr85ITluVoEkO8CnEUO4v673cm0Ha7ElLkeXyvIZUVJLY2vTeMrd3wPtpzG+CxfoKX55dnUHpo7WjgsQ1h8K/L5dmGdjouandZ3ntPjBVmvFjvrevBemjNaI7vcB51H0wTwWk0BtwJ6laPZxNBcKD7dxjM6HHBHYO2ve3PoKFGAQwnQ4sw3p3CVSO37hvQ3rva
#asSDxtXTxfRBB+I72c54eAytgYfyvvHwNJM0RnfM9kC9jxZcUb+bAozGh9HWhBGB7etuakjDR7uzF3tnoPU5Fc8QdPLogHRGcHGNPdHXzLaG6dhZ30bQWII+TgGLnopzvBH5WLoRvOk6hggWdc9ev9TNMyR9oEDDPSJPlWvrLt+dWM9O09gjpZl3GoeRzYy/TR2oQuMn13XuStZq1zeWHPlXxips6aP7Y2Yvt6P3LqDUmwQ6wPB11XvLt7rr4GjugSEvxqv/sTMSvQ94eKs7GNw48/1vc4H8WwFlvqn2XAmQJRQq/yljEcMDL/H9EMFeVtt8VwFOKJ5VB8g3wLMD/JBZHIH4
#VShRlpArJtMikQJrMlsnu1hmb7DCvSzHf7ZMZYWgVQ5EeIeSoiSwVKj1Fp98JRNZHSK2kVVGmJtcAYeCq0qudwlXUOxUkZcC6WOEzWS2UcgiUpFVC2TFGoif+IByy5OEqBjfoXpF+mCdFwcl37YVbPMkFlhcCVTGV4m4UaGpdcJlGkHMU/4m5q0cURSjsZs62G8FlYiP429dyTwjG+s8qxQ+I3Spqs/VvSxFBFzJkgLZqDyNGMWJG/kMgnuZuKFQ1PDtIjhC710pPgEhFjxBrJKWyeLH8IL9BVBLAwQUAAAACAAAAJxdrLoYlFcCAABQEQAAKgAAAFJlZ2ZpbGVzL0FkZF9B
#bGxfRm9sZGVyc19VbmRlcl9UaGlzX1BDLnJlZ+2WTW/TQBCG3zMS/6Hq3cgfcXBAHEiaCAQpqKBWiKDKiW0UAXGVD5UK8ddbnpkaiXAlOVhBq13Pzszuzj4a7+7d7YXmWqhQrWutdKQzlfqMbqW1lrpBM8Q6p1fTP9I59iXWOf0F/VSPFFIe6oHXp+hO8Fnpi4+5cu1HvdArZvqgS73WGw30nO+lxnwH2F7qFOtE77CN9F4X6M9cM2alGSvWzFirYs6JtmOeMMMGjyWrLrBvRzhhlu9E8dXjN4vNecOYWt/Qbxhxrz1VjqYkhiukGdJEP9RXhzrCf6CEqAJ211dML8ASU03q
#QyBWD+kxvkOkHr4ZvYG6+ET6qU9O4pjdzom9ZM8VngvWmhJdie5Yz5jhN8n/zP5mVni0fSKxDKtYcUOMa+dWsC+LttATz8c/y3Zu1sS58aht56uWsy4gHMErJot6tAFtQj911l1o5q5LkacuxehCfGyOHCmjrQ4qP/fFbFf5ec0strcc77bnp7HKkBMohk7YOMZUYz31M8AIZ3y7SClx2Ulg54SNiyjpgeXnvpjtIj/HjFk5n3YzTlin8mp3kFEsIFtiN8YVcgcpg2RBDfDIGdOhZthmeHSc5yHlZYTniNayLmxu8xNK6FLJfqcNswi/AFYJXilnp42wDB3hPdx5XraX6L6y
#cBd/+ltns/bdl62/h+zVmfvNb61Rzf1+7znpFH3YnKmlk86bc7byczXyN0GO9ZD+930x20V2njf069ZnZgWhrlNInGDgb83C73g7A2b0jfLMT9DANVNaexncv1YrH3lImbkvZv+amb8AUEsDBBQAAAAIAAAAnF2YiJKNugAAADQBAAAfAAAAUmVnZmlsZXMvQWxpZ25fVGFza2Jhcl9MZWZ0LnJlZ1WPzWoCQRCEv3PAd5B9gODFi+BBJBAIelijIThBNnGVRdkN/mSTl9d8OyIoQzNdXVM11efTGwUlSypq9rRJyVk723Ngx5+TJ9lCVInbzOR3soW4FHd5pONp8RBrzjMv
#at5ZMGSqXyoa8yqeMrFPCd4VKz1rMt1yJyMdv+wrvS9c4D5b0O/oi+Z9KX+fJOj8yzfbmLNhAgO1P/5Q6pzbf8SEiVkydRs+4+8DNQl9+Tpql/TiRrfnul1T/1BLAwQUAAAACAAAAJxdJHsBYMQAAABGAQAAJQAAAFJlZ2ZpbGVzL0NvbWJpbmVfTU1UYXNrYmFyX0Fsd2F5cy5yZWdVj91KAlEUhb9roXcQHyC66UbwQiIMzC5Gx5COhD9TDOmMOOrUy1vfnAiSw+bstdde66zzfX4mp2BNSU1Fm4SMd2cVB/Z8ObmXzUWluM1Ufi+biwvxLdfceK5oxXrhgaGaGa/ckeqX
#iJ6YiFPG9gnBu+RNz5qFbpmTkY4r+1LvXy5wmS3od3Sj2S/kL5MEnT/ZsYk5GybQV3vyhULnzH4eE3Z8a2SehdoPljHBIOq2PLp3sjZu9VTU0W1NN/7x//n7b1M/UEsDBBQAAAAIAAAAnF2Jv2+BxQAAAEYBAAAkAAAAUmVnZmlsZXMvQ29tYmluZV9NTVRhc2tiYXJfTmV2ZXIucmVnVY/dSgJRFIW/68B3kB5ARPBG6CIkDMwuxp+QTojpGIM2I5pOvXz5zREMOWzOXnvttc46f78vZOQsKSjZUych5cPZni92/Dh5kM1EhbjORH4nm4lzcZsGTU+Nm1ivPNJXM2VGl7F+
#ieiZkXjM0D4heBes9CyZ65Y6Gei4sC/0PnOB62xBv4Mb1X4uf50k6PzNlk3MWTGBe7VHX8h1Tu3fYsJb3xqYZ652zXtM0Iu6T57cO1obt+5UlNFtSSf+8f+0Lv+t6gRQSwMEFAAAAAgAAACcXVKaDv3FAAAARgEAACgAAABSZWdmaWxlcy9Db21iaW5lX01NVGFza2Jhcl9XaGVuX0Z1bGwucmVnVY/NagJBEIS/c8B3kDyA6MGLkEOQYMCYw/oTJBPE6BoWza5odJOXT/x2BIMMzXR1ddXU/P2+kJGzpKBkT52ElA9ne77Y8ePkQTYTFeI6E/mdbCbOxW0aND01bmK98khf
#zZQZXcb6JaJnRuIxQ/uE4F2w0rNkrlvqZKDjwr7Q+8wFrrMF/Q5uVPu5/HWSoPM3WzYxZ8UE7tUefSHXObV/iwlvfWtgnrnaNe8xQS/qPnly72ht3LpTUUa3JZ34x//Tuvy3qhNQSwMEFAAAAAgAAACcXQweZQfBAAAAQgEAACMAAABSZWdmaWxlcy9Db21iaW5lX1Rhc2tiYXJfQWx3YXlzLnJlZ1WPwWoCQRBE31nwH8QPCF68CB6CBIUkHtaYIBkRE9ewqLtBEzf+vPp2gqAMzXR1VdfUnI5vZOQsKCjZ0SAh5cvZjh+2HJw8yGaiQtzgVX4rm4lzcZs7Wp46tVjvDHh0
#Z8KMHmP9EtGQF/GYkX1C8C5Y6lky1y118qzjp32h9z8XuM0W9PtVUelz+dskQec/vlnHnBUTuHd37wu5zqn9NCZsmmXu3oqP+Ho/7mx4UrO31iq6qsvotKAT/3d9Ln+t6gxQSwMEFAAAAAgAAACcXaHaC+bCAAAAQgEAACIAAABSZWdmaWxlcy9Db21iaW5lX1Rhc2tiYXJfTmV2ZXIucmVnVY9RSwJBFIW/58D/IP0AkcAXoYcQMch82NIQJ0RzjUXdFU23/nz57QiGDJe5555zz5z5+30jI2dBQcmeOgkpn872fLHjx0lXNhMV4joj+Z1sJs7FLRo0PTVuYk145MmdMVM6
#DPVLRANexUNe7BOCd8FSz5KZbqmTZx0/7Au9z1zgOlvQ76Ci0ufy10mCzt9sWcecFRN4cPfoC7nOqf17THhrlpl7K+bx9V7c2dBXc7TWKu5Vl9FpQTv+7//cXf5a1QlQSwMEFAAAAAgAAACcXXr/aprCAAAAQgEAACYAAABSZWdmaWxlcy9Db21iaW5lX1Rhc2tiYXJfV2hlbl9GdWxsLnJlZ1WPUUsCQRSFv+fA/yD9ALEHX4QeQsQg82FLQ5wQzTUWdVc03frz5bcjGDJc5p57zj1z5u/3jYycBQUle+okpHw62/PFjh8nXdlMVIjrjOR3spk4F7do0PTUuIk14ZEnd8ZM
#6TDULxENeBUPebFPCN4FSz1LZrqlTp51/LAv9D5zgetsQb+Dikqfy18nCTp/s2Udc1ZM4MHdoy/kOqf27zHhrVlm7q2Yx9d7cWdDX83RWqu4V11GpwXt+L//c3f5a1UnUEsDBBQAAAAIAAAAnF0rP35GaAEAAIAGAAAeAAAAUmVnZmlsZXMvRGlzYWJsZV9BSV9SZWNhbGwucmVn7ZTRSsNAEEXvs+A/BD9A9MEXxYdQlYralrS1iJESm7SWpklJorU/r54MpVopUlRQQZZld+7s3pm7O7vPTx0NlShUqqlyOfIUaQCWq1CmGcgx3iFWiu3oEn+Gd4idYO9pWzu0TW1Yv1ZV
#Z+y5UlcVteHzsGpqYbfVZO7JZ0zVh3OqALYIpAESw9qjR/D7ujArA8/nq30tZ/vednWqG8tiS0emIdAtrJF5jrAKusuOAHRmKnLWHsIwNX2h9k3Na9tdqexcddS5jF3ydJlXiVDDW2qr6wS9HXDPkH9t62tzYYsNLyuxZ2piIiULvWN6AuvH2lZX5M9qa+mevQlx+rQmih5s7YB5qW/C+jv2FZ+8ud/z3ipz7hF5pPjSP1iJ36XogF+yTYyJRXKW6tohqzK/MbOCu49sDIg7Im55V1+543X0V6wms/mbWv7dfZgfyTs2jaXH54RCqjbA2wMJF6f1VlXDYqzzPl8AUEsDBBQA
#AAAIAAAAnF1G+q7wtQAAABYBAAAqAAAAUmVnZmlsZXMvRGlzYWJsZV9BSV9TZXJ2aWNlX0F1dG9fU3RhcnQucmVnRY/dasJAEIW/a8F3EB+gCOJNwYsQKi3WCkYqpUpoo5SAJLBRQ1++9steKMPszDlndn6ufxtKKvbUtDQMWHHgR67hROBX5km1FNXiAe/qQbUUV+IJD4y0Pr3onzwz988HOa8sSUmMOQtjqvbCm+qWzIqMtflClHK2a7B35aQ09u7m1xytOphvYwxcnFyYNTIbucSOM774VuuUzIqCXdxlKDqpBd8hU+9o4xV7HuPOdxvf9u/8H1BLAwQUAAAACAAAAJxd
#o5l5Dq0AAAAWAQAAHwAAAFJlZ2ZpbGVzL0Rpc2FibGVfQW5pbWF0aW9ucy5yZWdVjl8LAVEQxX/PynfY9llaSv6UJ5QSbcuSrCQWG+1qV+HL49wbD7rN3DnnzJmZ92tBQsqejDsFDgExR3EFN3KeYgZSE6FM2GEuPZeaCKfCDap4emVKNlYMGcmzZEOPUPMCoQkz4ZCp6oBIinGbDRkXTfHZCseqI/r6C85245W1nerKW9jNviLmYOtYnp3tHstvPC5dTmIedGjrqgo16soeTeXWl/Es859/95v4AFBLAwQUAAAACAAAAJxdJ120t+oAAAA8AgAAJAAAAFJlZ2ZpbGVzL0Rp
#c2FibGVfQmFja2dyb3VuZF9BcHBzLnJlZ82R3UrDQBCFv2vBdyg+gOiFN4IX9QcF0Yu0VcSIxKTWYMhK1xJ8efXLBtSCeC1DNnPmzJydmf14v6ampSLQERmRMWdhLPLKkjcjJ7K1KIhHXMkvZWtxK95jmx1tk4303XLGuTU33HPETL1MdMlUPGOin5H7Dzyq2VGoNjdyoWKpH9QeuJz13nL1Vmb0+a38eic5h2qVPNt9r7JKlWMjpXlRG/OiNemewvqhLnKX+t7iVC7wINfYaUzqx2kThdFGXJl14NmlXVTsp8m/bfcfbGEi7tVKnr4m+30z/TZ+zjzVW2j9pH/PObz2J1BL
#AwQUAAAACAAAAJxdRTXk7hgBAAC+AgAAKwAAAFJlZ2ZpbGVzL0Rpc2FibGVfQmluZ19Db3J0YW5hX0luX1NlYXJjaC5yZWedkt1Kw0AQhc+14DsEH0DaC28UL9JYqfhTSa1FTCm1jTEQEslGUl9e/RhS2vSiFFkmu3N2ztmZQ35/JkqVa6lCtZw8hYqVgDlVKvUN0uc2JSvIPT1zX3KbkufkZzpVh3WsI4sLsCvjz/WmjGpPPXsj4ZQax4HOUVnowzivGuiWd140U6AxPYRkD3oiH2vEOVTEXuidPmrjxiCPIBmaCyJGNdK9ZSW4a6ojtSeMUFvpE15hKqWm1sPJTtejrR57
#1K5AvpghsZeqZn4H7xLt2tSWOjcvNqu715fAWBVIThzizp2GsHz2GbP6nAe6wam++TPUNZ5NwEND/ufP7h+x7cTaKx/dzCraM+x3o9Ow25ygcTLmWx2ksI4/UEsDBBQAAAAIAAAAnF0nDvA4twAAADABAAAuAAAAUmVnZmlsZXMvRGlzYWJsZV9CaXRsb2NrZXJfQXV0b19FbmNyeXB0aW9uLnJlZ12P3woBYRDFf9fKO2weQFy4US5YiuwiRLLaC7tpo12tf3l5nB2i9DXNnDnznZnzfCxJSInIuHHCYUrMTr0TZ3Lu6vTEJkKZsMNCfC42EU6FG1Sp6ZUpWazpM9SfFSEe
#Y1zayiG+situwEhswEwTM+aqfSGXi1Rzaafa5Jp2sT/joKlYdfDXDejYVZ7Qlr1dtbELKkxM6fpR61qdaCrWtlS58HUU8/ZQoSWHN/MX0TQ3v1f/OiviBVBLAwQUAAAACAAAAJxdA+1PDtkAAACMAgAAIAAAAFJlZ2ZpbGVzL0Rpc2FibGVfQnJhdmVfQmxvYXQucmVnpZFRS8JgGIWf66D/IP6A0Itugi5sBUm1QkOJDJlu1Ugm6Gj4583HL8JgN9H4ePdyztl7vvdsX9sxOQUpSyrWtBiQ8Sa3pmTFRuZKNRctxS1G6ivVXFyITzmh4znmKNQz19w488SUW+6J6Nmn3Nkj
#tT6x6oSh86+6ViT6ZTIPMgt951bmDRMuVBI+RfW3D9pLuLf9ixnpFXMZUiTMdM3M0ObcZxVypJyFrQ+nW3MZ2xdhtmzs1TN3xLuoNH3xZ6dOzWn/f76/QupGTfd6DBk/GvvEYav/7fNTO1BLAwQUAAAACAAAAJxd7fviiekAAABUAgAAIQAAAFJlZ2ZpbGVzL0Rpc2FibGVfQ2hhdF9UYXNrYmFyLnJlZ8WQwUoDUQxFz1rwH0o/QNqFG8VFEaEgFZlaRXwi1ZmWwTIjneroz6vnPVG0lG4lPF6Sm9yb5OP9ipKKnJqWhg4ZBXNzDSuWvJk5ES2NauMOl+JL0dK4Mt5nj562
#y056h+bWOftaxG4YcirfNXccM1ErMzrjwnjCWD8j+NfM1GuZqlSYGcn3oF/L9oWFNY0g37MVsb4S/ztlkPmVJxZph4gEBva+qFDJXOjfpgm7zjK175H7pD4S73Ik3qbenIO07W/bvnnvnzc/918kllKk2XCL782HVuRmxjIOVC60lTNGne036P/cIL5PUEsDBBQAAAAIAAAAnF2EVRk1kQEAAEYGAAAnAAAAUmVnZmlsZXMvRGlzYWJsZV9DaHJvbWVfQUlfRmVhdHVyZXMucmVntZRBT8JAEIXf2cT/QPgBRki8mHggVYSISqiBGDEEYaWNhSVtlfDn1bevtXLwwqrZtM3O
#7Hw783a2H+8jxFhhDosNMtQwgMGCtgw5UmxpuaA35sxyXsOQ/pTemPMV5yc4wjHHIQ70PKCDK8bcY4IebhGgxe8E1/wG9HVxQ+8YIX1t3GFE+0CWPokJuTM+hjuMcUmLZTYJ54//vsOY0RFrs1hW+9UZ2yXZUgNDoqEOuRRbML6OM9o3UmaOU+nwPRoV4VXqPTMu4ehztZGmM7GcjvuRmyV5N9+Quyw4jE6uoGaeGQfKcMo4Q/0ivpfi+mV5zqg3cqzUz6i5YXyLFD9eu+zYlt7tUtWRejQSfakVvnx/QuNHwppKpnj5BWulLuxx5YyshDVbnrarflqdtbN/9WniuVdHsWty
#DPVMpei+Xd+sWMU/xOovEqqfUuYfefJ2CYEqzqVMTk8kT8HzqzzkeTlGzj6d4ulPmAUp0P0sesBXS3cHY63ol1ludX8CZZl75jek3/2D3B3fMkOfWosMPwFQSwMEFAAAAAgAAACcXYaQLSjqAQAAXAcAABwAAABSZWdmaWxlcy9EaXNhYmxlX0NvcGlsb3QucmVn3ZRdSxtBFIbf60L/w5Ibb2qxfrfihVkjFqOGqBVxS4mbRBfXTXE3RpH+9bbPnE1g1wSJxAuRYTPn851z3pOZf39PFSlRWz0NlMpTUx1dYkuV6VYPWGp4I7Qeuqcf+G/xRugJ+oo+a4H1UR/s28C2bfkt
#XSgm2pNP7G9sMXuGfqE+ezZEyH8z4lNd42uB75DOtas9Tj/TLxBOqKyJdqBj9BMdITcVsPfUJXtgeR0s+5wUIvfAy32Byl0G4PWJcPEJ/nJPAcj31Btbx84TaIvcO05IQO4g/7QKK5x+ZZjlDquF/iraJH5gWG19M66K6yW8pVbNnfXn/N3hTMJSNx5aHjkLiw0ssZ0UoadT8lrWy/WPODu2ahMdgtF9NuN57r68CnctIuICZ+kYa3Uq9fkH1JH32X1832GwZrwdaoeOTrE3zfLeeCvfS898iT5N8IRk3OB3t2T0OrSsxnHUhF7avDOdCXy/1bte7qFhM2/YWdPccTe/Il/+
#GFvToUx+cQ4KfL7kxdkFoW1zn6MbV93TWc1hiYYv9JVFhlZthnxvs7wxZvsz3pvZJ3lk9eW3uWa1ubiR3+VXraeQLotzfQS3qiW+nJ8lzWudfZ01r2WwtvmcbU2r+mqSi1/Bt4W0SCc72Hz9Me4rLIf8H1BLAwQUAAAACAAAAJxdAIeahP0AAACWAgAAGAAAAFJlZ2ZpbGVzL0Rpc2FibGVfRFZSLnJlZ6WQ20rDUBBF17PgPxQ/QHzxRfChxHrBViVaixiRamIJxKQ0LaU/r64cUYwoVGQ4l5k9s8/e5/VlRE5JSsWSmg4xGRNrNXNmrKz0RHOzyrzDtfhMNDcvzXfZZsfY
#ZCOsW445deaGeyKG8sVmZ1yZD7n0HpN4rsILGc9mR4w9M/sbzie5J3a8v5hxF3i3PrsO1BDL1rN3zAOFtVR8330ZZlL2gqav8Vd95xxaG9ENeMJAVY9yV+qu1Di31v67RL6FHY3mUrz9U8k3/R+uukyNSGzqzCJM/99ZX/2R3H3vA89I7ESXvR+9XchdBH+5L9Zruv3NT2E0PW18XRfNegNQSwMEFAAAAAgAAACcXWxwQr4JAQAA4AEAAC8AAABSZWdmaWxlcy9EaXNhYmxlX0RlZmVuZGVyX1NhbXBsZV9TdWJtaXNzaW9uLnJlZ22RW0vDUBCE51nwPxx80hcRwRfFh1or
#FS+VVixipETT1mAuJUkt/nn1yyiKIoeQ2dnZObt73t/GSlUoUamVagUNNdUcrlajSq8wPbIpUUkcdEO+IpsSF8R72tYOZ11r/g7gLtG8WBdQTu3foli5Fspg2ptax6ALnB5RlnClZrAB3dLZHNQ4H1OVuZtN49q1ifuM9fDteQQq0T/bpfU6QVN5mqAReK4n8JZ7vVNfZ8x3q4nONVBXHf4TeuqA+zplkp4i6gb4XGsMPzRzxS2ZO0t9c/TPHJH+7vYY7exrH+12WucFUxVEje7d0wbckoly73z0a2dd7/xzow3KQ3xWfpdE+36Fn7Nrtw9QSwMEFAAAAAgAAACcXYpZB9YA
#AQAA8AEAACoAAABSZWdmaWxlcy9EaXNhYmxlX0RlbGl2ZXJ5X09wdGltaXphdGlvbi5yZWd1kU9Lw0AQxd+54HcIPdWDYgu9WDypIEixtFSRpkg1axvQbEnShvrhtb+dtGAQCZP582bnvZ39+X5SqkyJvCoVijSW05JaoVK5dlRuQVMyTx7pETwHTckz8r7OdcF3opbZgNqNnV/oVR90R8QrstyYluQ1WwbqqSf0JFQ3WuMXMDlTUhnrisibd8Y/0rWhHVgcE1JtDQlKH5hQUvnEvmxSrfLUlM10p3tu86wXTTUhGvOPsTN1sT7W4yah4vXO6cpUOypDJr0Re7hrLFZzczG6
#NnSE/gy8uaf4j9r/tAZ2R1YetlVoburbTGhubYgPu2vrCl/Z+yS6tNf4/R1fJtgeUEsDBBQAAAAIAAAAnF3AnjQTKQEAAHQCAAAmAAAAUmVnZmlsZXMvRGlzYWJsZV9EZXNrdG9wX1Nwb3RsaWdodC5yZWelkd1Kw0AQhc+14DsU7yNarbSCV6mgiFWiVcQVSdO1BkNT0pQo4qur344VqVeCLLvzf+bM7Mf7tXJNNVapRnO1lMhrgm+uWpVe8BwSzbFK7JauiFdEc+wpdkeb2uKsa83urY50Qs2N7hVrCF6CNdAl9lAX6IkcstQDmI1S0DyeczwFqBnXg+90alaFf77Mdlpl
#6+hQoC/wxManpja8d8ZlQ32bJNWIPE/XGVm19ZnoES22riGWYX3NdMbtG4cnm3oGzgEdGtvAWPs278/Z/vfsf5t0QUa1nG/1FxzIz/AsjGGIOJjkVPtfkxzTJ1QExAGRBja18aj5gZSIB+V7e69qk5/xxxmxnrqKtKddZActyB7+iLfNHjzaSDvILiclM7Pj8b3ZDiPD/QRQSwMEFAAAAAgAAACcXSjbu8zNAQAAGAUAAC0AAABSZWdmaWxlcy9EaXNhYmxlX0RldmljZV9BdXRvX0FwcF9Eb3dubG9hZC5yZWellE9v00AUxOdcKd/B6qk9gODABcQBTCsqMESlIqpIVTmx
#UywSB3mThn554OexoyQOlYqqlbP75v2bfWPnz++BCpXKNNdKQZHOlesGLGihSncgJ3gLrDl2pK/4K7wFdon9Qk/1jHXAeoXdx5vrlqckJ1KqpXNnnBZkjcGabqWm7ClWxD5x7E/W1FFNdN0j2BNYc/DCntxZK/P6zmkGsnCt1PuBvum9PsD9Utf6qM+K9Yb9Wgl7jO9Mn/AO9QXfqS40AD830qdPw6GgagBJbFXgwUwXYLtzG+qdb13H5fBJOnyuYHTYmc12Rjf+1N1mcKzxlWf/gwqviWisTC899816rh5devfokO3wG1PjiW8Q3G/KanSNdNRmZa3iwRyWKLNWKOiY86Tl
#GLEviS9d78a9lmAbqz7fun7U6blRufcozR6iUGxWVTuR3fe4q9/Z3mSuzPCQuPrbSDUyHpO9HxsepVSfqpG/lxLGE/ax51+1E1zfcIWnMtuNEiPs9dy76mb//Bob751z69/6e2pqFlSdbXU5YqJ9vWXux/+p1iXPBedkT4XY01+Y/5So3MrtokPjYes/J/FsUm55vzID3tMRNU70C2vsezf5D9HmL1BLAwQUAAAACAAAAJxdap17JgoBAAAcAwAAIwAAAFJlZ2ZpbGVzL0Rpc2FibGVfRHJpdmVyX1VwZGF0ZXMucmVnvZJtSwJBFIXP58D/IP6AMKIvgR9kK5JefMskmpBF
#x21BNHZXbf989XgJ3fVLBhHDvJx77py5Z2Y+P4aKNddEC62VqqqevCJiqTIlyolcwsagBbiqR/gENgbPwWc6Vp1W0ZH1Z13rhj1PGulWbQVqMo90xxzAtXQP69SHu9KDhsR7FumgOEN3TPec4NizQQnxlD6lBqdyvft4oDfWIZleL1ZPDe13VGZawnjyB7pAM9bq20mL/V3Y0E7P8FxUqanBem3uJzo3r7t28ge+D3EZUF9C80SzvTdwJT99xpB5rFfTiLb3UGTa5maTH5jGlNzoB6+n/+K1ePeuhHb/Iy/9lpxzsl+++SGv+gVQSwMEFAAAAAgAAACcXYfOyDWHAQAA9AQA
#ACUAAABSZWdmaWxlcy9EaXNhYmxlX0VkZ2VfQUlfRmVhdHVyZXMucmVnrZRRSwJREIXPc9B/EH9AFFEPQQ+rWUpqopJEhuS6qbDtxrph/fnqu+MumAXZFnK9OzN3zpw5d3bf3waaK9JEsZZaqKSuAk3xLZQq0SueGtE5Voxd0jXxhOgcO8I+0p72+e1qx9at6rok50YjNXWlqjz2kVrsVWINtYkO1SN2rr4G+Lvm6YAYguuzAioMyXFWgn/BeoDD0NhMid9ZtTKYsZ44F7KnWGfgdHRvZ6rGMeXphf+yTsldWh8TnRjr9d93eH9BqutZY5j3QJuQOQYrgX/EPgY/wLsd0lcd
#DnWM8pu9z0BOUdg3tkUq5erWrNuE/P/TI8euZ9MV23x58O3hddr4dFCEtWPzCEunTwBeZHMUZX38Fu2Cs5HxanLSJz9kUmNu070nTuHV7Dt/iyd3t6H1kFososvFD7UOslptspa8BY5jrm0lw8jvs0gPFdi6O0tNDdeLB34DXkXQXP5KlT6cArQOCiL1rKfEukyyb86q289TMbAvzmxj+tbnxMMXGsK21fP1AVBLAwQUAAAACAAAAJxdX6BJkv8BAAC4BgAALQAAAFJlZ2ZpbGVzL0Rpc2FibGVfRWRnZV9BZHNfQW5kX1N1Z2dlc3Rpb25zLnJlZ62VW2/TQBSE5xmJ/xDx
#jCp44AXEg3uJgqC0igsRoqhyrlgNtmW7BP489NuxHUFDIbKQZW92ds94zpyzzs8fE6XKNFeujSoNNNZCK7BKtUp9BzlhNWWWMx/oPeslqynzjPkzHegJ10M98P0C7NjxiaZas3ugU+YzonLQXEu4GtaVV0ueM/AvXAtrSdjR8Fd6zI4l+AJ8yspM1yAFq4VuuJsdp4r1ljFjX5NHFxNWK+/P/PbS6ABlIe/rNr7SZzMWRlcgCVjV+pCA1d6XWN8ApQ3TgXP+qJFek9EHXemNznSkiPEKVRG/R3qFthNdovFMQ11oAj42cg7P2u6ksFUgu15dbr365Lc9gi1keWGHz3mGtSNn
#WNvBmohs6/+ciJc8N9Y813PX69frftYRauaMx9xLsBsYa/YEr2J3RVD9d/6nLX+XRXzH62jH6T7qG92xu/OrPQzK+jBFzjHwZO7EBSylK1JufenH/I64wDu808/hjWufwP25Ghc3Pq/3n54+KidErB1RU/e8daFh7MPX9dCQsXSVx/RR4PpGDwQ/UisPFduvk7rcd8/K2D2cOPpffdnp+723D823aSsV24W67dQ+2e/PXnGGE6pY8EyZ93M79reu9ldlhU/1H32u6LnQK/+/e7raRG1lpmaMyX8K48wqiu07DsFr/7dke/F39y1QSwMEFAAAAAgAAACcXf9hp2vGAAAAXAEA
#ACEAAABSZWdmaWxlcy9EaXNhYmxlX0VkZ2VfU3RhcnR1cC5yZWeVkM1qwkAUhb91wXcIPkBx46bgoorF4l9RqZRGxCZRQsWUJCK+vPo53XRbhjuTc87cc0/melmScyCl4ERFxIyMnVxFTclZpq+aiwpxxLt6qZqLD+I2j7RcDR5CfTJgaM8Ha0ZM6fHsuWbs2VN7ZaIaM1d7YcFSfhaYNx33+iZW5oTYnjsq5Stra4Y4pNmpr8K0pj41G+/UHPmh670iZO+bbsOXjpkdTTrup/APKU8h8d/169W1I+Fb//vMY3iXsV+pHv/3uwFQSwMEFAAAAAgAAACcXRSbchueAAAALAEA
#AC4AAABSZWdmaWxlcy9EaXNhYmxlX0VuaGFuY2VfUG9pbnRlcl9QcmVjaXNpb24ucmVnlY5RC4JAEIS/56D/IP6AsKDHniIIoohTi8iIwCMPQkOL6M9X40EQvsUxx87M7uy+X1scJTkVDxoCDJaztIYbNU8pM7lOrBIP2Miv5TrxUnzMgEivT89jz5yFZnYcmZIqz4itSMRTYtWGTE473W6ouChlzUncqs5YSrtrg+XgE8MfJeaq3+qikIkQCd2ehEK5VnXh03OGf3WPOt1ffABQSwMEFAAAAAgAAACcXbE1KH7DAAAAUAEAACgAAABSZWdmaWxlcy9EaXNhYmxlX0V4cGxv
#cmVyX1ByZWxvYWRpbmcucmVnXY/BSsNAFEXPWug/lHxAceNG6EKkRRCLxEYRp4g0sQ2ERNqmsT9fPRk3tgzDvPvunTNvfo4vlNTkNHRsGZJSsLK3ZceGg52Jbqlq1EOe9Te6pbpWXzHi0jXgIu437rj3zivv3JLJS1Uz5uqMJ+uU4NnwKbPjQ1ph50Hi0rqR/ecFTmcL8loTfb7WP50kSP7miyrO2TuBG+/ufaGWXFgv4oSJr69NtWZzHmO6MtXG3JqpxMreOS9hbL6LOuc6/vr/6tm/UEsDBBQAAAAIAAAAnF01ioUhugAAADoBAAAhAAAAUmVnZmlsZXMvRGlzYWJsZV9G
#YXN0X1N0YXJ0dXAucmVnXY/RCoJQEETPc9A/iB8QvfQS9BAiFGVFRhEZoighhIIW0s9X40Igcbl3d3b2zu583icKSjIqWhoc9uTcVGt4UPNSxRdbCFXCDkfxtdhCuBSeMGKsM2Rg98KClf6ciVmzxWOuGBMoeuKWbMRGhOoIOSgPhDyeUq2lXWqSZ9rd/Iq7unLl0V81snrT2yQgUUy0fbdhxM48dfnVNnM1vSC1SiqukpZvP1Lp5XLpMtPbmtOMqfnqn5/H7n4BUEsDBBQAAAAIAAAAnF2+Ka3tzAAAAHgBAAAjAAAAUmVnZmlsZXMvRGlzYWJsZV9GaW5kX015X0Rldmlj
#ZS5yZWd1kF8LwWAUxn/XyndYPoDcuCEXwiKGEMm0/F3LojZZvjyenZAbvZ2283vO+zyn9/lYEHFmz4WMFIcJB0KxlCsJd5GO1EjdRb3DXHoiNVJ/Vl+lTEWnSMGqLta2+xu2xJp2cN8ZDp45tkVvYjtTYzntNH39eubJG7GT3QvNd0WXvnZZEjBgRIumvoEcm/rv0mMo1WcqzWXGQnxiZCzX2NIi5aUinnWJeKo6Ks//7phv+Lvf2tJLcott0+zvZImGaGbvtKdmr/J7Pi+U1wtQSwMEFAAAAAgAAACcXdUUtrVzAQAAvAQAACkAAABSZWdmaWxlcy9EaXNhYmxlX0dhbWVf
#QmFyX0ludGVncmF0aW9uLnJlZ82SW0sCURSF13PQfxgEH7tQ9FIE3awg0xgziSbyNqWgjszJzD9ffWd7IUUiKCgOe+bsy1l77cv7W0Vt9dRUoqGcAoWK9YTN6VmpRlhyeNtoCXqgG/wp3jZ6D31H69rkrGrFZA/bib2vqa4O0QG3DsdnCEBMNDCkhiH4LIn5Y7P6PAHSR/f4Z7zuGsoRt9Ry3OlcF/C61YOOVYZziFbQNXpZJe6hIv5FnWKr6ND8kS7h1bB8DnkkVzTDH6PfG34GFIetgLzC1oHjq5+PzcFvWmOTN/t8hxbX1K715PP5qj9VUJ3W6PsYv274VTx968QAcUsq
#z1NZyeotoYfUW6TeaCnauLIDWGasY3k4LovLzDrgYwJdWb/8VBo2p4whTKMK2IqTWVVsS1pzET/jHGFrofntiGY7ERmTLqdmm/u5siyoI9vdGH9InOee1cacfVtbWNzEkoIzYov9rONf4e1sl19s22K07/Z+8d1/msUit7+djZcPUEsDBBQAAAAIAAAAnF3seEj30AAAAMoDAAAwAAAAUmVnZmlsZXMvRGlzYWJsZV9HaXZlX2FjY2Vzc190b19jb250ZXh0X21lbnUucmVnzZHNSsNgEEXPWvAduhYUNz6A1ohgRPCX0kipNSTBkMKXVO3La08+ui4IQsMwhHuHOXOT/P68
#UNHwzpIvWkbck1PotXQE1jqJ00q1VI94dh6cVupGfcYJp9YhB7GnHHPNjVsTZoxJOefBSuyZ9DvrkYwju6WUVls53+pxZHZRddz6bFhJm8eE9fZyJqnUCzF5weufb1+6GaQttm+11ruQuOBDXtBbxYvDSri/LP3up7z9ZUjdfHN/Hr/FlVdr+T090x/Sn3uS0rN2Jf7vbH1vAFBLAwQUAAAACAAAAJxdsN160LwAAACqAQAAOQAAAFJlZ2ZpbGVzL0Rpc2FibGVfSW5jbHVkZV9pbl9saWJyYXJ5X2Zyb21fY29udGV4dF9tZW51LnJlZ8WO3QqCUBCE5zroHXyBopseIA5G
#kSaYJJER9kMJoqBG9vLV58HbrmPZc3Zm2Nn5vGNlKnRRqadqOQp11Q2uVqNKLxgXNQOVYEdb9Ao1AxfgqcaaUEMNbO810kIrtnY6ysjTTBvKpY+4B1SkRHP2c5w7twTtzpRTrlqwse4NXMvr8xd64JvarHmfIcE904k57bN67J1BTZ/v8COXRwpDMo/Z5zdoS61RuywB6SLF8KFlDBdT7tXcrf+QvesvUEsDBBQAAAAIAAAAnF1wTwKXtgAAADgBAAAmAAAAUmVnZmlsZXMvRGlzYWJsZV9Mb2NhdGlvbl9TZXJ2aWNlcy5yZWdlj90KglAQhL/roHcQHyDqopugC7Gi6BeN
#IjLE0kIIBQ2kl6/GExQRh2WZmTO7s8/HlpSMmJyKEguPhIu4khsFdzFDqalQLmyxkV5ITYUz4S4t2npNGqb2jJnKsyNkxhIXRz1kru5Km7CQGuBLG7FmK94zzEoTr5p7UiXaEMhTo0J8qTorQ8Bv3kCzc/2JpL0TOUb1NSEzrjrrwSSzGZi7Io7ak/w5bfpyVsYT0zNXfV/nc2FdL1BLAwQUAAAACAAAAJxdL45s3bQAAAAoAQAAIAAAAFJlZ2ZpbGVzL0Rpc2FibGVfTG9ja19TY3JlZW4ucmVnVY/dCoJQEITnOugdpAeIuugm6CKkKPrFIokMibSQwgMqSD189XmKIpZl
#mRl2dvb58JUoVSSjUrkceYp1hstVKNMNZoCagAzY0QY9Q03AKbijplpUXTXbO400YWerUFMt5KrPDDVjumhjzVEDrdCGWsuH9yyzxPGK75GOuRCwU6EMPqdPZAj0n7faeuep0hzs/p1ZfPLtbaYGNw0pDG4XLleeMZWi9PAq7W+RuvaTX7W/X70AUEsDBBQAAAAIAAAAnF2sNjXaIQEAAGYCAAAkAAAAUmVnZmlsZXMvRGlzYWJsZV9Mb2Nrc2NyZWVuX1RpcHMucmVnnZHdSsNAEIXPteA7hF6rCCKK4pWKgn+QWosYkTRNQzBtJNlY8vLqt5MINZeybGbOzNmZM5Pvr6ly
#rTRXqbVqBQqVKiNWy6lSS+SSbA4qwYGeyFdkc/AKfKg97XO2tWX3lNgVHIddqDHOQrESIrV2QI63H9Yrts6BllY7NWaFv8Qb6vrlnhvXGY7BnYoW25i+Ai/RO16N9VVTGF7Zi651wzTPeqPKhElD0L0ewRON8UNF2BIVjq6xvY50h5LEdNV9Lhqoi6jnu1fWyw12FJlmH++yF9iC3KexWup3s2SGX03rCB2NZv0MOV5Kt791dnXAObZ7hHpfY0ZlzxzpjO/adjXXif2hzdP1CMn7TTqbJtNtv7vxxuYeep0FvPYfXfz9AVBLAwQUAAAACAAAAJxdvivMGt4AAACwAQAALgAA
#AFJlZ2ZpbGVzL0Rpc2FibGVfTW9kZXJuX1N0YW5kYnlfTmV0d29ya2luZy5yZWelkF1LAlEQhp/roP8g3W9YqLlBF2FF0icaSWSI5SoLobArbP356tnxRq9jmHPmfd8zc2bm92dEzpIZKypKGgzIWMiVrCn4lrlUzUUrcYNn9UI1Fy/FbQ5pavvshb9yzY05L0y45YEe594T7rx7an3uVccM1a54YiQ/CObRip/W/dAzfxibU6NCvtTn9rB5VUUP2/HQc63Vsywid86RvbU5oaPWJSH1fBcntNS68ok4FbWMMqbmTGU7wTQ5du6Ut5jqILrf/aUfe8v4Uj0zqmJDM05jH9u2
#qXDxzwq1/wFQSwMEFAAAAAgAAACcXQVjw1upAAAAEAEAACgAAABSZWdmaWxlcy9EaXNhYmxlX05vdGVwYWRfQUlfRmVhdHVyZXMucmVnVY7BCoJgEIS/c9A7iA8QdegSdAgrksrCoogMsZQQQkMN6eWr8T8UsSzLzOzOzvu1JyUjJqemxMIn4SqupKLgKWYiNRXKhS120gupqXAm3KdDV9WmZfrIjLluDoQsWOEw0gxZajrSXDypARtpU7bsxfuGWcvxJt+LOtGHgP9snmYl5U4k7mS+2YxN1oizbhN5uXJNhCseytn42Ay1X5v8MQOT9le9b/KmP1BLAwQUAAAACAAAAJxd
#K+tD4bcAAAAuAQAAIgAAAFJlZ2ZpbGVzL0Rpc2FibGVfTm90aWZpY2F0aW9ucy5yZWdVj8FqwkAURc9a8B+CH1DcdCN0JUJBWiTVijhFokltoGTAtAR/Xj2ZbipDMu/e+3Ly3vWypqahJNLRkpFTcdRr+eHEWWdmWquiOuPd/GRaqxv1Iw+MPUMG6dnyzNxvNuyYspKXq15Zqle8WecE78inzI5CWqXzIvFgHWX/ZYH72YK8Xzv6/sb8fpLAwrTly39F01pGTyxS3Xe0fKQJR84S9fsNZ/oFe75llSZPvru0ackk7fX/3ABQSwMEFAAAAAgAAACcXVDQkHb2AAAAgAIAACYA
#AABSZWdmaWxlcy9EaXNhYmxlX1BhaW50X0FJX0ZlYXR1cmVzLnJlZ7WSUUsCURCFv+eg/yD+gKiHXoIeyrSkrLBIog0x3WRJd2FXk/589e1EhNBDCHG5zMw59545w70f7wMyciYUrKho0CdlKlaxoORNpC2bWRXWDe7kS9nMOrfeZ4dd1zZbsR8449w79wy54IoWR8YhPWNLrsulbMKNXIdbBuL9QHpqjtUuVC94tmPCurtEhaUnSj3k8uteEq6Ns1DJZKpARqGw4DHcNTmJ2UY8eTJVr4ieqcjXhE0O7beKfMJBzPaz9n5VOQ0/tZdaJePVvGOcuTbR6zI3n4a///DWjqoy
#20Sx/iFzb9RKx6JjXvRav9sy3uovmt/7E1BLAwQUAAAACAAAAJxd8cZO9PEAAADEAQAAKAAAAFJlZ2ZpbGVzL0Rpc2FibGVfUGhvbmVfTGlua19Jbl9TdGFydC5yZWdtkN1qwkAUhOe60HcIfQApiCAtXtmARSqitUWMiDGphupuSdTQl7d+OVVQkGV3mZlz5vz8HT6VySmRV6lCgQZKtYQrtFWuX5gQNQN5cKAP9Bw1AztwQzU9cu51Z/cZ7sXy54q1JjrQUCvzD7Thj1H/+YR3D1oYysxvSKU5FbbmNlFHXToYa6a2RnQ3APX0Dh4RG4Ijfq8vMkrLTGHezDWHL05apOtJ
#I/x2RFTxDv16ruiijyrS0/kP2J304maNGn16c+3bxA7PmZrUS/XNLmPVqd/kj42b2owPesUhJPq8sQSuxVvazhM92YYvz3nb1T0CUEsDBBQAAAAIAAAAnF0IL0K/6QAAAKABAAAlAAAAUmVnZmlsZXMvRGlzYWJsZV9TZXR0aW5nc18zNjVfQWRzLnJlZ12Q0UrDQBBFz7PgP4R+gCiiD4oPpSqKrZVGLGJEaltLIG0hiRR/Xj07glIZZnfvnbl3d+frc0zJihlrNjRkjJizkGtoqfmQubBaitbijAfrtdVSvBIfsce+sctO5KnceegnvFLZnTEgdz3k2O6Mrn7ppjL0uR2t
#kdAi+Cudl7LJ7Ul04wseeaHPkJ7qvueBe8/aNbdWC12GXHLPWH4UzJ0ula5Tc65voSahWr4x37yzYPv3hZ6V53eZXvyvVZvW53hN59/Pfnoa+5cxla7+09AnTW5OwmHbq8OZ/puY54yTmN5fHPxOMuU3UEsDBBQAAAAIAAAAnF3N1YmnxwAAAEoBAAAiAAAAUmVnZmlsZXMvRGlzYWJsZV9TZXR0aW5nc19Ib21lLnJlZ1WPy2oCQRBFz1rwH8QPEDduAlmIKIZoIioRcURMnJgGMx1GxfjzicdeCNIU1fdRt6v//2YECjZETuypMSZnK7fnQMlZpqsaRFFc4029VA3iQtyi
#QdNTpZJqQZ9nZ+asGPBKh7Z9xdDeUXviRTVjotZjykx+nJihmR9mR9Mjn76Ycb9dZsJRR+kOhfr9Lhkj+y6lBJWrv8svP3IxzZQs0451X8+dP6T0rc4Ra3tuYkh579Yu/fqs+9H6Em10PHiLfHur3/58rQtQSwMEFAAAAAgAAACcXQItSb6RAAAA3gAAACwAAABSZWdmaWxlcy9EaXNhYmxlX1NoYXJlX2Zyb21fY29udGV4dF9tZW51LnJlZz2PQQrCMBRE31rwDl0LihsPIKUgqAgqilgpgqUNlASSiHp5dRpEhiG8P2Ty83kfMVhuOB4EMrbUNJoFIp6XJoVSI3LijINy
#r9SIrXjGhKk0ZJB8ZsyCpW6dqMhZMWcnFXKl9o20p2QkB1q1dVLNU5ynzpgostZpuavtmjbsfi+XSpy4J6vWVrlPv2i4/Pfo/QVQSwMEFAAAAAgAAACcXTXqDwrpAAAA9gEAADMAAABSZWdmaWxlcy9EaXNhYmxlX1Nob3dfTW9yZV9PcHRpb25zX0NvbnRleHRfTWVudS5yZWe1j91Kw0AQhb9rwXco3kdifkq9KAhVsChepNYiWiRpUwlII41YRHx19cu+gRcyzO45Z3Zm5/x8L2jYsqZlT8eAgppntY43dnyoXFhtZK18wJ31ndVGvpXnHBMbhxyEfOCSK3vueWLC3HmF
#7IZb+ZyZuODRu2XjzD2l02qVCS/izqjNnl/7asq5+JMRQ1bWT8zS3yJSsoAj79p6JSrdJuZU1N8rUSyq1GsSz4Qvp03d+9VfW1/Mgpv3cKbWl8HDGWOOjP/1lOtmaIzcMguect+lqlHgiThy+yqokXqmo74nVVuHvo38755+AVBLAwQUAAAACAAAAJxdvbmavbkAAAA2AQAAIAAAAFJlZ2ZpbGVzL0Rpc2FibGVfU25hcF9Bc3Npc3QucmVnVY/BagJBEETfOeA/iB8gXnIJeBARBImHTVSCIyK6kYUwK250k59PfDsiKEMzXV3d1dX/fwsKIjtKairaZOTsrVV8c+TXyki2
#EJXiNnP5o2whjuJnuvR8LZ5SLBkzceaDNUNm6mWiKe/iGW/mGcG/5FPNmo1quZVXFbfmpdpXLvDoLah3sqPpj/KPToLKPxz4Sj4bJjBw9uyGqHJuvkoOO26PVg/yVZpvbu3Qt6NO0zte0k3373ZfExdQSwMEFAAAAAgAAACcXVf1Lz8aAQAARgIAACEAAABSZWdmaWxlcy9EaXNhYmxlX1NuYXBfTGF5b3V0cy5yZWeNkd1Kw0AQhc+14DuEPoB4443iRa0VwZ+LahVxRdKmNoE2Kcn2z4dXv500WguCLEtyZs6cOTP7+fGoTLkSFVqqUqSeRhoTq+RVak2kSzYDFeBID+RL
#shk4Bx/pQIecfe3ZPSF2bvWxBprAjnQHM9aMv2u+ayrn6IVutYZXarzQY2bRt61opSEdR5zAjc1thNt0E0nhL8xVmGRs9TX+0ZhStyI/5b5bZGAevDkIvp91qStmfdKrOuqzhx7oVvfgPhN0wY5v8ObpHpsnpxsUg78Cn3XO6fdOHXpzGKX59TsbdCivmHpi+w0Zpza1C5t0SCTRizlswcy/t9rs9MyctHQKb2kaiY7tRbbP3/VtnFSb974g07zOfxSb+wVQSwMEFAAAAAgAAACcXdHOsYDGAAAAUAEAACMAAABSZWdmaWxlcy9EaXNhYmxlX1N0YXJ0X0FsbF9BcHBzLnJl
#Z1WP0WrCQBBFz3PBfxA/oOiDL4U+FUEoFkmrUhoRMakENFtiJPrz2pMVWmSZnblzZ+7evV4WFJRkBBoOdEnI2do7UFNxtjOSLURB3GUuX8kW4lI85JG+p8NDjC/GvLrzyYoXZuolojc+xDPerRNSc+BbzYa1armdiYob66D2jUu595aqd3SinS/l752kTM27qFLItPMjTvzYC3GnYhkd9nQTdFDHt2tfbvWO5tvcNLrYeq/Zq9PjWQ9NZDOe4m//z+Dv5238AlBLAwQUAAAACAAAAJxduCPm3bUAAAAwAQAAJgAAAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnRfUmVjb21tZW5k
#ZWQucmVnVY/LCsJQEEPPWvAfih8gunAjuBBRBPFBtRbxiov2KgVftIL682o6iCJDaJPcCZnXMybjRMqZGwUBIZ69tIIrOQ8pfbmZ2Fk8YCk/l5uJn8Rb1GloqlQMa4aMtLNiS49IeaHYhIV4xFz/IU7fKQNpMV3zHTPlHZSaCF75jrGxXHoh7NTA8d/WafPORXtlt7LXxjrU1CHTK2/XJHKPGm+bXpibev3cUKMj7WYZKW275jfN72Ul3lBLAwQUAAAACAAAAJxdVxL6PdAAAABQAQAAIwAAAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnRfV2ViVmlldzIucmVnXZDhSgJBFIW/
#30HvID1AaKhk4I9YEsO2wJUi3JBiF1mwXdjNxJc3vx0EIYY7c849c8+9M3+HNwpKMip2NHSYk7M21/BDzd7Mg2ohq+QdXtVr1UJeygdc03VdchFiyZSZNe+seOKFiHvPFbFnpPbIs2pK4o2EhTiWRWx1rfUu7RQF77Z/xcZbuTj9l02ZmP+Ub0NdLC6Ntfj75JPa/zfMWztvJmrM3Ro9hozouw/FN+5dPsL8V07U+nzZI7cm0aftkquM5bvwDxl34dXn1QvVR1BLAwQUAAAACAAAAJxd6PQ2puoAAADAAQAAIgAAAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnR1cF9EZWxheS5y
#ZWeNkM1qwlAQhc9a8B1CHkDcdKN05Q8tpS7SRhEjEpu0BGJSTCSmD9/2u5OFupPLvTNnzsyZmfv3u1KmQolKNarkKVCqL2KVah3VEpnBZqAS7GkJf4TNwAX4QQMNOX317I6JTa0+1l452Z5pxVTVOukbHPM6m8DmoNYqN3rSC93W2mmikEkC0ELv4FBv+IEibKlPlBpTTIm80u0Dv6RPx0W63SpC70SGyy/gb3eIUD4zT24bOsZ1cTajR877A9rajD7M9S6XDVy/A5ops/h6hGlML9HI/uf6dEor6ty/zi3vmUz3W51+jXePyj9QSwMEFAAAAAgAAACcXQcb+BedAAAA8AAA
#ACkAAABSZWdmaWxlcy9EaXNhYmxlX1N0aWNreV9LZXlzX1Nob3J0Y3V0LnJlZzWOSwrCAAxE31rwDsUDiBvduRBRBEGktYqoiJ8ixdJCK0gvr74WJAzJZJJMvp8dKTl3Ct5UBIQkPOxVvCip7cxUU1khD9iql6qpPJcP6TMwunRaHFiwdGfPmSmx90LZio08JrIOOao0241DQeaVNRd5Yn1kws1I9GhcriJr/Wu1yJyqPmVLZ2pnTq1vj7lzF3+vrMdi6Fcj8/+zBj9QSwMEFAAAAAgAAACcXXmXsYvSAAAAgAEAACIAAABSZWdmaWxlcy9EaXNhYmxlX1N0b3JhZ2VfU2Vu
#c2UucmVnXZDdSgJRFIW/66B3GHqAqAtvki7CRgIpxZ8kOiGWFgPmwMyI+PLZN0ejGg7nZ6299t7r7P3XlIw1C3K2lCQMWfIhV1JRsJNJjWaiXJzwaLwwmonX4hbnXLhOOYm7LXcb8+e8slKdMDpmz618wEtzS88645k7enZ5YkaHiQ6GogfG4onaVBy8+3TlptzEeODeLm9Wza2U826PwP/fBOttVBSxX9XwHhq+fl0FBnI1/ymqjllN/cD3KnrY8RJ/cuYcLj2vdbCNygVXcTp/18+k6v0NUEsDBBQAAAAIAAAAnF1cYhfi6wAAAMIBAAAtAAAAUmVnZmlsZXMvRGlzYWJs
#ZV9TdG9yZV9TZWFyY2hfU3VnZ2VzdGlvbnMucmVnZZDdasJAFITnWvAdljyA9KY3lV5VoVLsRawWMaVUE5OAJJAfgi+vfnsstUGWZHdmzpmdPefTp3IVilWqUy2nUIlSuFqNKh1hpqg5qAQ7rdAr1BxcgB810gNrqIF9Y7iJ9f9oqwPVTnPwjq4SttQeL6fFr6PXc3MK4DLL4ahrSZGi+hwJCTyX4FnhlIEq01puaNgDu3ujV72Rd61vvWjJW0LQuz7AS9yn4Ij9mqEztwTmPl+k/lwi/FoqfH2B3p+C97xl8+eG5ftTar4sW6AZ59urF70XXn1qEhZ/c4vpeebfWUesJ5vz
#/+V9L1BLAwQUAAAACAAAAJxdyCAQEOkEAADmFgAAHgAAAFJlZ2ZpbGVzL0Rpc2FibGVfVGVsZW1ldHJ5LnJlZ8VYy27bRhSddYD+A+FFV07RAO2mRRaB7cBCbUkQ7RpBFBgUydhEKVElKanuxzc998wM35Ypy7EgiOQMZ+7j3Ofw2383KlILFahEbVSmHDVRobrDXKZylaoHzJzhbYRRgrGj/sT7FG8jjBcY/6p+Uj/j94N6w//vmLvAmhz3D2qJn1Bd4RpyJlBrUsjJQ3jfYX6gTnH9aniIDDH+a+XhfW72CZ2IPJsyvzP8P6tz9Qfk/aRu1Ym6Bp0JRkN1hfG1cvE8UVPc
#E3DKsdcDtxAzl6Dn4zkBNf1u2uAxBb0VVsh6kaiOwvQRvQa4ik5fKN0R+C/Ac0bdAozf47qhzoH6jShWf1VEr7Avwr6EEgSYCdU/wFY4RpTJx1Ww2NBW93gSq3mQYkG9cuoosx6evQradc0cIJWR7mERHVMz8QAfXmgRbOJw1onCjcHgtAOBU6P/820xws6YuohHu+QfgvK98VwfVIRnRI6izUsjWeV5S3lC0EzMDpfRlxsfFKSrElf3dmN8jnEGj/aJ5hKUdkVooObYJzKviZHEwV9FrP9If37ACjvzOqiJFEv4nDxfYTQGxf0j8yndxsavE3IQK/xLD/zeOm7na/WeMF5y
#+oGPu7ZczFHEsWgnvhUTG7+gsB2jdz3pXzGP5c/mcCj8xINS5qIFPcZmFdfUybAWTSnjIDN6LrhS9Mx6e9pL6viUZs38YTVpZoR69hjTghGfd4kfl3lbKlrCLPVg8sHfsEJUVLuuTO6wOwhMxZK3IVdqSzRRu0AWPIEOF3i+xP0E7wZA8Iwaj9RHYHmD+QlnXqJ+JYWfh1xvJevy9RLjmNVtw8iQNXNaI90R1VN2ITajlR1Zs3OKGpnapYQp11p0pRuQOV3hUmqzAt2cFGa0WM5o8CuZ0GPv52Cdh9UL7padh+0qdL9g+4e06Nw80zsEhSVKJG5NrIt2Y3K/2yFyu6zxwVh+
#zRwo+J2bjjuhpffz3bbn9cHNBd+MkT0vMBgDyxlpZbCe7Qvr0msefdA4AgWNvYc1+1Kr5g/x1o/sagLIqy0lM6nJI7oz1H6a4Drk2WLXHrdPjnAxt8LzFGtWtHaZP4eYmUM+4TvCGhc2vAZNqTlj08MmPbuPo9oOoTCkDyfEw6e3BwbJtw1fFARkZc7YvqcHyGmgiZ9eE+GN6FlWiHYMv4Z/9smeotuQUrtGr6ZXDB/VqW+3sS27bnCfMdvk5jTmmZqZcTSnD8a01B28wdas2ES/9c/SKhItPqu0roxp62Tsm45C57v+/mw7kZR4Sp/qsZeJTReU078WFYw8vrNx65hc+JXn
#sWq/I73DstYtXDQ0HnF2xD5rH9z194W4YUuno3YewmO1dIKz1FiRr6zyA9Cvnjn2qSbLrf2cQ/kc5txMHeOpLbv+xiOWOW7U+2PmgdB0C7YjSHi61l7QRU17yJpvwkqXkJlez/YIM+7bVL4D3dfq4DHzkgdKCXNdGVVaDr8jF2gdV5WOsEvqNufyu4iOwbZej+Fvq0zZrZYcl7XoefqbjFBNGBdVGbXMpU6v4c3WI77U6s1jXjZhpCfm+5cguvuJ+mjr95pdIkTntoXxi7A4I2gcu78ZlVZrZ4+mR++G/yf8JdovW91pPQfrTkafv6rRMy1wKfvQdpe6HZ9favg0TwFnlKn8
#9lq35KG1v+GMizn/mXr/D1BLAwQUAAAACAAAAJxdpCeqZLwAAABIAQAAIQAAAFJlZ2ZpbGVzL0Rpc2FibGVfVHJhbnNwYXJlbmN5LnJlZ1WPbwvBUBTGn9fKd1g+gLzxRnklpUQaI5k0Nqy400ZrPjx+d6as2+me58997jnv10qxjEIlypXJkatIJ7hMd6UqYIaoMSgBO1qip6gx2IC7aqvDaapR1kYjjXmz1k4DeeS5oKkWYE9zelc+d6IjmbkC0iKYCYkH+oTsr+arPptP3gOH9Rv0+iQ+P5xhrpT1zirVaoEuuJ4w23LGFlNYdg8f8S6lN3hv1TSGSQpcff7Oy71D9cot
#/89vY1sfUEsDBBQAAAAIAAAAnF0CJmP9/AAAAMQBAAAgAAAAUmVnZmlsZXMvRGlzYWJsZV9VcGRhdGVfQVNBUC5yZWdVkEtrAkEQhOscyH8Y9pJb8OLF4CFIHqJG8BEj2SDGXXUh7Iq7q/jnTb7pQTAMM1Nd1dPV07/nmTLlSlToqFJOI6XawJWqtNcJ5gk1IyqInd7R96gZcU7c1L0arFvd2H6Am6gmx6tDrVlOkV54V4EqbUFOP1qCU/Nx5O9wuTAO5M8Sj+AS4vD2pDuqp8Ye2JnV+uZM8fE9fOpVPfqea6E+PXT0yL3QgLuD1tUbaqwx2jPdzuBHxgyotqJ6Yd5rHGP9
#n9D0qtOY6MPq+L9Vlrch58u6iPAp8fM/CFoNruG64Bx8sDphkkPq+pqJqZHaoKPNPFHLJny9LtP2+w9QSwMEFAAAAAgAAACcXRBYLZiaAAAA7gAAACQAAABSZWdmaWxlcy9EaXNhYmxlX1dpbmRvd19TbmFwcGluZy5yZWdNjsEKwjAQRN9Z8B9KP0B68eihqCAIItEqYkVESwlqI40o/rw6CQgSJtnZyczu573G0nDC8cSTYKio1fPcaXmpM5ZqxZx4wkp6K9WKN+J9emQ6XToRWyZM5dmwZ0ihPCM2YylesFBtKKUEd5jguChlzkG8Ul0y0us5x4k3djE15X/PXL42Omr9
#vQohK+eo2/IQTxkImfDbK+ALUEsDBBQAAAAIAAAAnF125yenZgQAAHgaAAAoAAAAUmVnZmlsZXMvRGlzYWJsZV9XaW5kb3dzX1N1Z2dlc3Rpb25zLnJlZ91ZWW/bRhCe5wL9D4RfmgCNUSNNkLTog2srjRE7Fqy4QRAVAU1dhHWBpKyoP77tN9/u8hLpQ2bs2hAkcq/ZmW/OXf37z0cJZSo9mclSYvHkRPoyRF8siUSyQk8LoyFaM7Q9+RPjEUZDtKdov5Bt+Qmf7+U7fn9FX0dGpOfJBLM9rB3xWd5rid6xBGibeX35KnPSD/E7xYj2+jIAhT53X2C8hx5txxxTeh4oBPj4
#KV8+6I7J/ZJ7K6cH+Or4kK2QvyqVhxnaO8IK80zsOt3nB+4zBY1lbr8YnAzx6ROnPvpU9s/yVt4Br0/yRfbkFFieoPVePqB9ClRaaHfxnFGiJahFWNuVI+wb4H0GamasW8KqC3oLzIgoS1LSgo7O2G9G94lrKBectQJ9n5gM2f6LvG6Bj4WcgUZAvM8oRZHOM3kuO9Tua7y1SOMMlHXmlvyG3yWtoie/cFb+k7eH41rtxKmlFBE18+JUTx30KVrJo8X5ubzi99UGOOseK2uJE2mTiz73XUd0cy1mXq3oGK+dUALjkZnOBjZWaN8cPT+mmlYNBuArsb2ZX83Tmc7HJpzfT20g
#/p/YQItRamy5i9Czi7UX5DsgqpnmHcdfEH0iRtWTS7G7iT7+wPqkhHLCXQI5L2FZ510+f1doLxhd44o4/dg97vWGHmfkObQYq0zDRrzL5ML1DOPRbjIZshxmsmuH9pBYTuLUqx63/jbLTNfd4wW+L7HHz3ewx8s72GOT7OIsdJ/xy61dt9gpWmp9A9pMMSM8BEvN59AyhxrjA/rfgmvf18rqbDiP83XX3ixe5OODRyRWxPKAkcIn4gNKEDL7eozumVSmmlbtaSXWw9gFOeqndfEwzTBGbxOim7DeXtjn4Fb54ljeoO8jENLxJrR4SikjVEERKYTUQIsSmzgzsSuzaKO6mdF3
#6m3gNpF9xcrAA9rKk6Lcs+cZH2/3nWFvUs8Yj3cStUvyNGPZu7QtrZAMhYA2PbX1n54cMsrOAjsV2XLX1pQPMf8Zq9UVRclVMifXJtmiTT6bpXlsTx1NU67LO1sV2t5Kc8jleegJbTt/RjkCNc/GDBf/Ynl6z1ZT70nditxUpL1diGIf0OuztV2BW1W2arYqqDt5OPwXlNrkI5OJJozFoaVXzEtL3kSNKu6SnsACR6Su8w45el67/33r9yiVUeVZpXo4hgUbzagnNaMHv1B9PCNPY3uH1rvUXx5OXsrO2d+i1ipjW7a934nxua2nIvqdmWGyfDMIN18rfZsok0fjpITF7eKN
#08dbW3FUn5LdXdL6qWNkrdPjed2nbQ3vvT7YR+SqwsVUVxOrI3dv6vLpG6KVyXRdDPOSHsKm9kDxEO9HeO5h7ABStyrtrQ3aY8obEu/rSj+mN5ZPpU7iom/pnDnjokrdJq0O9+hz3eVS7lTSNPdkWYy42uJ2aqxtbnXndBHK39bm9J+MM2o14cyrbkivutW+C82U46vTiJN3/aZSZW3XYNCxsl8VWQ22/wFQSwMEFAAAAAgAAACcXbPg76POAAAAlAEAAB0AAABSZWdmaWxlcy9FbmFibGVfRGFya19Nb2RlLnJlZ52QUUtCQRCFv+eg/yD+APHFl6AHCUOwMq6ZRCsiaXYh
#75W7htSPr767JuhrDMPuOWfmzOz+fE/IKVhQsiPSIGPJSi6ypeJTpqeai0pxg0f1SjUXF+IOLdrGOWcpn+kzsOeJGVeM9ctEdzyIx4y8ZwTPIddyE7pJD9zq+KJzqXfJq/MCp7sF/T6sqNygUD/dJOj2JrM269r7P7XW5rxb9SUzTTs2nboxohtF2RvVld3bI48ml07epVcvuEhvPI69z8gfqn+q7tl7xX+7HfIXUEsDBBQAAAAIAAAAnF3CPmRxHgEAAFoCAAAlAAAAUmVnZmlsZXMvRW5hYmxlX0Rlc2t0b3BfU3BvdGxpZ2h0LnJlZ6WRT0vDQBDF31nwOxTvlVKttAdP
#qaCIVaK1iFskjWsNhqYkKVHEr67+dqxgPQmy7M7/N29mP94nyrTQvQo1qtRSLK85vkq1Sr3gOSKaYRXYLV0TL4lm2AvsnnbV4Wxry+6tjnVKzY3uFGkMXow10hX2WJfosRyy0AOYjRLQPJ4LPDmoKdeD73RmVom/Wmc7bbJ1dMjRV3gi41NTG96pcdnR0CZJNCPP03VJVm195npEi6xriKVYXzOdc4fG4cmmXoJzqPa/J/zbPCsyyvUUm7t2ID/DJrefCBEHk4xq/4vvCX1CRUAcEWlgUxuPmj0nRDwo3zt6VZf8lJ9MiQ3UZ9YD7SN7aEEO8Ld5u/yzR5tpD9nnJGSmdjy+
#tx+b+gRQSwMEFAAAAAgAAACcXciEfZ3TAAAAcAEAABwAAABSZWdmaWxlcy9FbmFibGVfRW5kX1Rhc2sucmVnXZDdSgJRFIW/a6F3EB8g8sKbwItIIQi9GLOQjoQ/owzGjKg59fLZd05UGIc9Z6+99lp7zzl9PlFQsqSiZk+TjJy1tT0HdnxY6csWokrc5FF+J1uIS3GHS648FzRSPHPHvZoJL9wy1i8TDXkQjxmZZwTvipWeNTPdcisDHRfmld7fXOB8t6Dfmx2xv5Q/3yTo/M6W17RnZAI3ao9OKHXOzYNbzFRsmKe5PatHI2q2STPye/DEuWs7p+mfWv90/bTVT61FV1Sn
#uUuu02v8nfbvy8T4AlBLAwQUAAAACAAAAJxdEtENqiwCAADUBQAAJQAAAFJlZ2ZpbGVzL0VuYWJsZV9MYXN0X0FjdGl2ZV9DbGljay5yZWeFVE1v00AUnHMl/oOVCyCFCg5cQByqCgmJwiF8RBVGlbHTxKrrjWyTkD8PzJvdtR2HCln+2Pcxb97b8f75vUSJGgUc9miRYIEV1rS16NDgQMtbekuuHNcJvtLf0FtyXXP9Eud4zusRznS/pm2JDaPMm6NiZI47VVnT0smXyOoRHG75zMLd4CetdR+fYcvLo2TMjnVLPSNaR1/LKj/4NpZP5LH4yCknbsPLeHXEs842ykpwT18l
#bKtkePvJVBw9lvkUc1U7cO0ZVQHLuG8V94xo24Bh3tjDKnBrWdeFCuueX+zkf1zmwrN1wrqO0Y9DFetmF6bhjmbv2bX0+ZkXiilZa4g2b6WIrmcTuY0ZxKpmzTTLiHDLp03Zz6umLnx+RPlMzFLe5kRjxt0ztUpmt2l5nrZvtfJOtTPusRQbF7qdnfAZ8ivt+6CNTF2XYXrjbmcjr+8pwXXoP1f/Uw5d6M/vt/VRBIXEXTkoYzWZmHFrhLzmVxKUNVXHQ7r0WE2IzMTi33/OdFeW4rwJmX5/DDHjv1SJ/XxU/1Thgy4KZW813cOR/ltVj9+bEF/qv49qMutOZ0tk5j2N/gmn
#Ka3UsY96+N+P6jjvz6RveIf3PMeucYNLfOEZt+DqIxV5w9Unfi+Q8m0nUSdd2w6m+CAs25U2+FIcn5cp8cbnyvHpmBL5lybiFNHQcsHcnZSTa7rfxXCGq6DJi5EWL3tlzfCGsXvhFHilE3e4XvSd2v0XUEsDBBQAAAAIAAAAnF3wOQbe7gAAAI4CAAAjAAAAUmVnZmlsZXMvSGlkZV8zRF9PYmplY3RzX0ZvbGRlci5yZWfdkM1KA0EQhL+z4DvkBSL5MZEc45qgaFaI4iKOBEmiLOhu2Bg0iK+ufjuecvckQ890V01X18z3V0ZOwYKSN9Y0mLLkSWzNKxVbkZFsblVaN7iR
#r2Rz68K6xwEt1z57Me5ocsq5XbfMuOCShKHnjIlnIndGKhu4khtzTSY+jchE1bnqpfolj84M7PoLKmy8UemikN91E1R5Z8Vz9FoztebWnpIX8Y0dv2jKg8hSDyuzuVngw1eccMyRKi26emsaCR0GZodyCX2zgWzHqNmxeNuenujIvW3fkE/u/+Q/svjqvjO6TkytFtHpf/ynOn4AUEsDBBQAAAAIAAAAnF2vVfxDKgEAAHQCAAAoAAAAUmVnZmlsZXMvSGlkZV9EZXNrdG9wX1Nwb3RsaWdodF9JY29uLnJlZ6WS3UrDQBCFz7XgOxTvK1qttIJXqaCIVaJVxBVJk7UGQ1PS
#lCjiq6vfjhWpV4IMm/k/c2Y3H+/XyjVVplKN5moplteE2Fy1Kr0QOSSb45X4LV2Rr8jm+FP8rja1haxrzc6tjnRCz43uFWkEXow31CX+SBfYsRy61AOYjRLQPJFzIgWoKceD73RqXkV8vqx2WmXrmFBgL4hExqemN3zvjMuGBrZJojF1nqkzqmqbM9EjVmRTQy7F+9rpjDMwDk+29QycA7X/veHf9llQUS23WL1rB/IzbAp7iZBxMMnp9r/4HjMndATEIZkGNrXxqLnnhIwH5fuOXtWhPuUlU3J99dh1T7voLlbQfeJtvh3e2WONtYPuIQmVqYkn9mY3lTEvMMy0b3/Gj2zb
#xE9QSwMEFAAAAAgAAACcXX/yDJS7AAAAOgEAAB8AAABSZWdmaWxlcy9IaWRlX0RyaXZlX0xldHRlcnMucmVnVY/LagJREETPWvAfxA8QCbgRXJmIEHUxPkJwRERNHJAZGR+jP5/kzBUi0jS3q6q7bvfvzwcJKRsyCo7UiNjyLXfkRM5N5k01EWXiGjP1XDURp+IWDZpGlUrIOX3enflkSZepfpFoxEQ8ZWwdEftmfOlZsNJtKzPUcW2d6X3XYp53i/U721H2p+rPm8Q6XzmwD3uWyiLsU/evXXB4lUu4qA3Mk3Gf78nm4d46HX8rgsOGdrjrES//N5b5B1BLAwQUAAAACAAA
#AJxdQWcncBkCAAC6BQAAJwAAAFJlZ2ZpbGVzL0hpZGVfR2FsbGVyeV9mcm9tX0V4cGxvcmVyLnJlZ62UW2/aQBCFz3Ol/geL51IlqBeaqg8RoS1qLsgxiaq6SojtBFTHRBgCqOpfb/N5sB0M6UVttYKdy5nZ2TOz/vH9VEMlCjXSTKkcuYp0hS3VRGMtsLTxDtFG6I5O8I/xDtET9Od6qi3WYz2y32ts7/GG4By9U18xK8pzLWMOsd6CuWKflJm6aIlFXeZnBZqyj7El4By01DJl53zilA/U9lFnaqlH3S7aoTz0no6RXfnsI7JNuFvf8vhgY+TUMqWm74PqaA/5K7amrRfc
#KwJX52aRtqmkrmdIDfS6XuHpg6ljCfGFWBugGshNveT/mz5blTVyL4zLSNcw1UHuGuOJxXrUl7FxjXasG6QAybNaI6LfgJkZG6F2jOfVtcr5LoiQ/Zw8A+vmOvvnxv/NCuNZTx29RY+N97bm+GM7L7IOZJ2IrZfjtehUT7DMbDIGSBnmkvOm4LNeZfxOyjNCm6i+LuykcKOD+zqiE7vsZzpgb+HrwEzbenhEjZ5OsbtmOSBbQEUjci7766s6x1lfV2enOrX+xk194+/WJjCwCv18Soup9Eteq6wWfW7hjYj9YtEnhpn+tofbefRehb0/jd7KozMeI2pxwY2IX49qPnhmB9+v
#84c5cvlN6NprHVhM7YGXtfm2qq/r/76vWl6bB2ae37n209m/Ry/oe5Sjg7JnF0TNS1TPpuBv+ll05B5fvO6ivn/5GhTvPfvdAVBLAwQUAAAACAAAAJxdAtB7LC8CAADcBQAAJAAAAFJlZ2ZpbGVzL0hpZGVfSG9tZV9mcm9tX0V4cGxvcmVyLnJlZ62Ub0/TUBTGn9cmfodlr5VANgU0JC6gQoRBygYxlkBpO7Y4V7IOtsX41dXfPWu7FhY1apZyz5/nnHvuec7hx/dzDTRSpERTparJU6wbbKkmGmuO5S3eAVqCXtMZ/jHeAfoI/YXWtM7vqZ7Y9xrbPt4InJMSfTFpgW4r
#0D3eG85JkeMEbWSoXnZLqDvOMbYRuBpaave6Gz6R9QNVfdSldtWlYg+trQ56V6fInnzOhGwTXhVYHh/sEDm1TKnph6AOtIf8FeyWNtVUQxu8JtZzXesl3yZSk78RNTlbCK5p0jYoh2hg6dGHbeIa+qYLq/KNdlQv3XGpI6T31BLoVv2iM+84h9atMXgXWQc3t/7HINaITumQY8n1KOKdifXRRZ+SK6CmGKt7ZUz0Dpip9THSK+Om/Cvz1AIRcV6Rp28TsGTsyji7LbHkJqBGvQPqjW0uZviHdlNsrPVKb6lGp3qGZWpz1EdymB6V34F3/DpOJsUdkc1fQG+H9uKHrB/qmM62
#OF1XW8j7dKmN1/F+TI0dnWP3zHJEtpCKEnIuZsJXderdLJTnrTrj/qOX+ta5e5va0Cr0s8nOJ9kvOpr38yLjdhd7TNRnizsDP+Tu3/G2kUXvVfr2p9HrWbTrYMxseeAS4h9Gba288wDfr/NHGXLxv+PEdrtvMfUVe/h4E6u7+H+3Md+pDv5Z9ub6inlf4uZwHWe4sGDrGtysQHWN+b9hMudiic93Oa/sX3Y/3273/QRQSwMEFAAAAAgAAACcXb+KCpvqAAAAjgIAAB4AAABSZWdmaWxlcy9IaWRlX011c2ljX0ZvbGRlci5yZWfdkMFKw1AQRc9a8B/6AxXbaNClFEXRVqhi
#KEaKSRoJaFJSixbx19WT56p7VxImb+bemTv3ve+vhIqagoY3VvSYsuBJbMUrLRuRU9nKqrHucSffylbWtfUhe+z77bIT4p4+51w6NWPOFdeMOPGcM/YcyV0wkU25kTvjlkR8GpCxqrnqjfoNpTtTtv2lKqztaHVRy2+7SVV5Z8lz8NoxnebGmYYX8bUTv+iER5GFHpZmuVnKB5F7yhBDjom9SUEml5sdiGb++xwxEB+Yxc5GYpFYZldpXtj/ycOfvEcSbh2HDUO7mqD+P9+pix9QSwMEFAAAAAgAAACcXcZAqeQcAgAAwgUAACEAAABSZWdmaWxlcy9IaWRlX09uZWRyaXZl
#X0ZvbGRlci5yZWetlFtv00AQhc8zEv/ByjNFDb0C4gHSICLSNnKTVggjmtpbYpHGVZw2iRB/Hfh2Yqe5VAUBWlk7M3vmsnNm/fPHmVINlCjTWLkChXL6gi3XSENNsdQ5TdEy9ECnnA85TdEH6Dt6qk3WYz2y7yW2d5wm4AIdg3E6wCPVrVlmXkfqoqdk6hK5jNVCGxjqssgW64Z9iG0ALkDLLb/P9JE876nugz6rpg6Vh2hHaqN3dIIcKmLPiDbidl2LE4HtI+cWKTe9CapBlZG+cZOq9pF3sO+yNrSNvMXy0hbne0jP9casG3rG2gZfZ6+zV/WWfVff9cmqrBB7at10uqJX
#DeSW9dzfNKHazLpxhXaia6QYqW21OrxfgRlbNxK9sE4vrsWuvwaRsJ8Tp2d8rvf/3Bi4Xui55zWg5pSuOGN7wnnfMjrjwHPRNz6HK965nmAZ23T0kDzmkhvcgPds+Q6P5jkSm6quLixTssZhk2pr3KKJfMhe46xBb+rG4jE1tnWGPTTLIdFiKsqIOWM40vIse2YXp2d5cqO1m0bWwVubwdgqjIo5Lecymnd2ta8l1zXOHd5fzf8Uvz41/I7HauF9sNS/P/XeLLx9Jx2zFoLL8F/12r83Z4Ozh+MnBXL2Z2jZi+2ZT+We17X+vpZf2P99Y5Witja5JsWdKw/M/x1+CveuwMdz
#1i7wm8xRHZuEv2G05OQOX77xssJ/+SeUr95/vwBQSwMEFAAAAAgAAACcXYNKtF2zAAAANAEAACAAAABSZWdmaWxlcy9IaWRlX1NlYXJjaF9UYXNrYmFyLnJlZ1WPwWrCYBCEv7PgO0geoHjpRfBUBKHoIRpLaUTSJNogJKAtqS+v/fKL0LAsuzOzO+zerm9U1BQ0tJwZEVNykDvzzYmLzEy1EjXiERv1k2olrsXPPDE2hgxCfjDn1Z13dryQ6BeLlqzFCSv7mNTasNezJdOtlFnomNs3et+1lP5tqX4/TnTztXr/ks6zDG45X2zDLVGP+3Tu1zsyd46ijl/IFc5ETK1t+LFg
#Ej76H4/vuvwDUEsDBBQAAAAIAAAAnF3K2XoJ2gAAAIgBAAAoAAAAUmVnZmlsZXMvSGlkZV9TdGFydF9Vc2VyX0luZm9ybWF0aW9uLnJlZ12QzWrCUBCFz1roOwQfoNSFG8WVCJaii2gUMSLBRM3CRJIroS9f/e6QtiiXkHt+5szMvf+slatQqlKNagUKlekEV8up0jfMBDUHleBAK/QKNQcX4L7e9cF5U8e+IdwUNcUX6IYzs7pCiS7GJdYv0BXXgdwbuudzy3M6G/L9ExTH3dcV+Hz+lvQvZtpor7Ei5g1Bcy3BkRbcQ8X8Sx2pbSwjg5lZtwq+brVYz7vH5PlZKuvmXjb1
#mb8T7WyS7t+eUbvlJ76jvdMFp2sruxrhaoxPNbDX+j89y3oAUEsDBBQAAAAIAAAAnF0Z9cvNygAAAFIBAAAhAAAAUmVnZmlsZXMvSGlkZV9UYWJzX0luX0FsdF9UYWIucmVnVY/bSgNBEETPs5B/CPmAEAi+CD6EoAiiwpoLISOSZGNYEnZlNzd/Xj0zD0oYmpmq6q6u+fmeUlCSU3GioU3Gmo1cw56aL5k71UJUidtM1GvVQlyKr+nS87S4SjXngUdnZrwzZKxfJnpmJB7z6jsjeL9wLzdlkPTAk44rnSu9Kz7cF7jMFvQ72FGboFS/TBJ0OfPJLuWMStA758hCdSWT85YS
#dtx1sG/v5Ei1YZv2bOyPbOSWpisSik4dbp0+Jeecm/Tf/9P/+3usX1BLAwQUAAAACAAAAJxdqZJEhcIAAABGAQAAIgAAAFJlZ2ZpbGVzL0hpZGVfVGFza3ZpZXdfVGFza2Jhci5yZWdVj9FKAkEUhr9rwXcQHyC86UbwokIQJC9WTaIJEV11KWbFtdZevvp2IlCGYc5//nO+Oefne0FBZENJTUWHjJyduYoTR77MDHULVanu8KR/1C3UUX3LDT1Pm1a6L4wY2/PMkgfm8jLVhJl6ztQ4I/iWbGXWrKTlZh4lro1L2X9e4Hq2IO/DiqY+6l9PEiSfOfCe5mycwJ29n/4QJefG
#r2nCrr/vE3OmV/EmqdCvuZd/SptGqwZ21Im2oZ92vDz/+zb3F1BLAwQUAAAACAAAAJxd/H3ZtucAAACAAQAAUgAAAFJlZ2ZpbGVzL0hpZGVfZHVwbGljYXRlX3JlbW92YWJsZV9kcml2ZXNfZnJvbV9uYXZpZ2F0aW9uX3BhbmVfb2ZfRmlsZV9FeHBsb3Jlci5yZWdVkO1Kw0AQRc9vwXfoC0SstbV/a0xRtBVasYhbSrBRgjUpiaIivrp6GopQltmZO3c+7u7vz4ycgiUl79S0mJDxZK7mlYpPM4lsLirFLW7lK9lcXIi7HHDo2WevsXsizrm0644FV1wTM9AvGOljuQvG
#soGp3JAbZuYnTWbk1Aenl84veXRnYFdfcMKbFZUqCvldNcEpH6xZNVo3TOBMX/Pc6F+Lx6S8mJuKUrdl25pV8+7UukxVpXi5nR34MtPVTjly/4kn8sWJaGh0rP42PaMBHfrGkT6xo2dV7N23M/bu8M38/6c29gdQSwMEFAAAAAgAAACcXQt2uuG5AAAAMgEAAC4AAABSZWdmaWxlcy9MYXVuY2hfRmlsZV9FeHBsb3Jlcl9Ub19Eb3dubG9hZHMucmVnVY/BagJBEETfWcg/iB8QApJLIAcJQsCYwyYq4oiIbnQh7ASNWf159e0IBmmG6aqarqk+HUcUlCyJVGxpkpGzktvy
#y4aDTFe1EEVxk6H6RrUQl+JH7nmw7mikM+GVnjNjZrww0C8TvfMpHvBhnxG8I196Vsx1y2X6Oi7so94XLXCbLei380X9vlS/TRJ03vPDd8pZK4GOs3/+UOqc209TwhZvcrvErs0VZZ5VqzS55Cnt81/t6271OQNQSwMEFAAAAAgAAACcXX2XtXy5AAAAMgEAACkAAABSZWdmaWxlcy9MYXVuY2hfRmlsZV9FeHBsb3Jlcl9Ub19Ib21lLnJlZ1WPwWoCQRBE31nIP4gfEIKQSyAHCULAmMMmKuKIiG50IewEjVn9efXtCAZphumqmq6pPh1HFJQsiVRsaZKRs5Lb8suGg0xX
#tRBFcZOh+ka1EJfiR+55sO5opDPhlZ4zY2a8MNAvE73zKR7wYZ8RvCNfelbMdctl+jou7KPeFy1wmy3ot/NF/b5Uv00SdN7zw3fKWSuBjrN//lDqnNtPU8IWb3K7xK7NFWWeVas0ueQp7fNf7etu9TkDUEsDBBQAAAAIAAAAnF3L3HeEuQAAADIBAAAtAAAAUmVnZmlsZXMvTGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fT25lRHJpdmUucmVnVY/BagJBEETfWcg/iB8QcjCXQA4ShIAxh01UxBER3ehC2Akas/rz6tsRDNIM01U1XVN9Oo4oKFkSqdjSJCNnJbfllw0Hma5q
#IYriJkP1jWohLsWP3PNg3dFIZ8IrPWfGzHhhoF8meudTPODDPiN4R770rJjrlsv0dVzYR70vWuA2W9Bv54v6fal+myTovOeH75SzVgIdZ//8odQ5t5+mhC3e5HaJXZsryjyrVmlyyVPa57/a193qcwZQSwMEFAAAAAgAAACcXaay1AC5AAAAMgEAACwAAABSZWdmaWxlcy9MYXVuY2hfRmlsZV9FeHBsb3Jlcl9Ub19UaGlzX1BDLnJlZ1WPwWoCQRBE31nIP4gfEOIhl0AOEoSAMYdNVMQREd3oQtgJGrP68+rbEQzSDNNVNV1TfTqOKChZEqnY0iQjZyW35ZcNB5muaiGK
#4iZD9Y1qIS7Fj9zzYN3RSGfCKz1nxsx4YaBfJnrnUzzgwz4jeEe+9KyY65bL9HVc2Ee9L1rgNlvQb+eL+n2pfpsk6Lznh++Us1YCHWf//KHUObefpoQt3uR2iV2bK8o8q1ZpcslT2ue/2tfd6nMGUEsDBBQAAAAIAAAAnF1LOPK5wAAAADwBAAAhAAAAUmVnZmlsZXMvTU1UYXNrYmFyTW9kZV9BY3RpdmUucmVnVY/BSsNQEEXPWug/hH5AKUI3ggsphUJJF6lVxCelbWIJLYkkavTn1ZMnKOUxvLlzZ+7c+f66p6Qip6ajJSGj4GCt5ZWGTysz2VJUixPu5BvZUlyJJ4wY
#+wZcxHhkzsKZBzZMWauXiZbciteszDOCf82zmh1b1QorqYp781rtXy5w7i2o92ZH31/JnzsJKn/wwin67JnAjbPvbqhULsyfosOhu1L9bJ09sosOUqdye4Zc+3dRI+cqXvb/Lv+u7OMHUEsDBBQAAAAIAAAAnF3m/JxYvwAAADwBAAAeAAAAUmVnZmlsZXMvTU1UYXNrYmFyTW9kZV9BbGwucmVnVY/NasJQEIW/daHvID5A6caN4KJIQZB0EbVFvKWoiSUoifjT1JfXfrkiVC7DnTNn5syZy/mDgpKMipo9LVJyvq3tObDjZOVVthBV4hbv8jvZQlyKOzzx7HvkIcaMAUNn
#pnzRZ6JeKnpjLJ4wMk8J/hUrNWvmquVWEhWX5pXaVy5w7y2od7Sj6S/l750ElX/Zsok+Gybw4uyPG0qVc/PP6LDtrkQ/c2fXLKKDxKnMnjY9/zpqZHTjZf/f7com/gBQSwMEFAAAAAgAAACcXZAdk8XAAAAAPAEAACYAAABSZWdmaWxlcy9NTVRhc2tiYXJNb2RlX01haW5fQWN0aXZlLnJlZ1WPwUrDUBBFz1roP4R+QKmLbgQXUgqFki5Sq4hPStvEEloSSdToz6snT1DKY3hz587cufP9dU9JRU5NR0tCRsHBWssrDZ9WZrKlqBYn3Mk3sqW4Ek8YMfYNuIjxyJyFMw9s
#mLJWLxMtuRWvWZlnBP+aZzU7tqoVVlIV9+a12r9c4NxbUO/Njr6/kj93ElT+4IVT9NkzgRtn391QqVyYP0WHQ3el+tk6e2QXHaRO5fYMufbvokbOVbzs/13+XdnHD1BLAwQUAAAACAAAAJxdEECdxQsBAAD8AQAAIAAAAFJlZ2ZpbGVzL1ByZXZlbnRfQXV0b19SZWJvb3QucmVnhZHdSsNAFITnWvAdlj6AKNQbxQspitJqSjWGYqREm6aBmpUkNfjy6renxb8bWZbdmfMzs2c/3hOVqjSXV6dGThPlKuAatar1BnNGtAR5sNMd8ZpoCa7Ah9rTPmtXO7aP4cZk5HplV9Q5
#ZVpb/TO3lsonuJARNDJurSlnWnDLTWWtF1QzwyHWaUndCuRMu6BzToYz90H3Xhca4nWqmUaKNNAp50xXnANil7ommuqG2LlulcBPjBnjbGWuSlNLqQmohm/YwVWq33P6i+MfflM6x3owVz1UPXjz/jDbR04PSmymSzx6XlPYayI6xnTbTLinE7jO5j7XkU35ex1s+wetCPV2+yP/1fW/fuoTUEsDBBQAAAAIAAAAnF3C0KqxyQAAAFIBAAAkAAAAUmVnZmlsZXMvU2hvd18yMF9UYWJzX0luX0FsdF9UYWIucmVnVY/bagJBEETPs+A/iB8gvuQlkIcQEgIhBjZekEwQdaMs
#Cbth11t+Xj0zIESGZqaquqtrTscJBSU5FXsaOmR8sZZr2FDzJ/OoWogqcYexeq1aiEvxDT36njatVB888+LMlBkPjPTLRAOG4hHvvjOC9xtPchPukx541XGpc6V3xcp9getsQb+tHbUJSvXrJEGXA7/8pJxRCXrn7JirLmVyPlPCrru29m2cHKo2fKc9a/sjG7mF6YqEolOXO6f3yTnnNv33/7n8PdYZUEsDBBQAAAAIAAAAnF1vFMRQygAAAFIBAAAjAAAAUmVnZmlsZXMvU2hvd18zX1RhYnNfSW5fQWx0X1RhYi5yZWdVj9tKA0EQRM+zkH8I+YAQAr4IPoSgCKLCmgsh
#I5JkY1gSdmU3N39ePTMPShiamarqrq75+Z5SUJJTcaKhTcaajVzDnpovmTvVQlSJ20zUa9VCXIqv6dLztLhKNeeBR2dmvDNkrF8memYkHvPqOyN4v3AvN2WQ9MCTjiudK70rPtwXuMwW9DvYUZugVL9MEnQ588ku5YxK0DvnyEJ1JZPzlhJ23HWwb+/kSLVhm/Zs7I9s5JamKxKKTh1unT4l55yb9N//0//7e6xfUEsDBBQAAAAIAAAAnF20MaUsygAAAFIBAAAjAAAAUmVnZmlsZXMvU2hvd181X1RhYnNfSW5fQWx0X1RhYi5yZWdVj8tKA0EURM9ayD+EfEBIFm4EFyEo
#gqgw5kFIiySZGIaEGZnJy59XT/dCCc2lu6rurVv98z2loCSn4kRDm4w1G7mGPTVfMneqhagSt5mo16qFuBRf06XnaXGVas4Dj87MeGfIWL9M9MxIPObVd0bwfuFebsog6YEnHVc6V3pXfLgvcJkt6HewozZBqX6ZJOhy5pNdyhmVoHfOkYXqSibnLSXsuOtg397JkWrDNu3Z2B/ZyC1NVyQUnTrcOn1Kzjk36b//p//391i/UEsDBBQAAAAIAAAAnF3Juc5suwAAADoBAAAlAAAAUmVnZmlsZXMvU2hvd19Ecml2ZV9MZXR0ZXJzX0ZpcnN0LnJlZ1WPy2oCURBEz1rwH8QP
#EBdxI7gyESHqYnyE4IiImjggMzI+Rn8+yZkrRKRpbldVd93u358PElI2ZBQcqRGx5VvuyImcm8ybaiLKxDVm6rlqIk7FLRo0jSqVkHP6vDvzyZIuU/0i0YiJeMrYOiL2zfjSs2Cl21ZmqOPaOtP7rsU87xbrd7aj7E/VnzeJdb5yYB/2LJVF2KfuX7vg8CqXcFEbmCfjPt+TzcO9dTr+VgSHDe1w1yNe/m8s8w9QSwMEFAAAAAgAAACcXdI2YnW6AAAAOgEAACQAAABSZWdmaWxlcy9TaG93X0RyaXZlX0xldHRlcnNfTGFzdC5yZWdVj8FqwlAQRc+64D+IH1DcuBFcaUtB
#6yJqRZpSiok2IIkkatqfV0+eFCrD8ObeO3PfzOW8JCMnoaCmok1Eylau4kDJr8yTaiYqxG3e1EvVTJyLezzSNVo8hHznhbEzKz4ZstAvEk2ZixfMrCNi34KNnjVfuqUyrzqurQu9b1rM/W6xfkc7mv5c/X6TWOcf9uzCno3yEfbp+Nd3cBjJZZzUJubBuM0/y5bh3g4Df6uDQ0I/3PU//m5s8gpQSwMEFAAAAAgAAACcXc1/uFq6AAAAOAEAADEAAABSZWdmaWxlcy9TaG93X0V4dGVuc2lvbnNfRm9yX0tub3duX0ZpbGVfVHlwZXMucmVnVY/LagJBFETPWsg/iB8QsnEj
#uBCJBEQX4wtJhyDOKAMyI75Gf97kTAch0jT3VtW91dU/9wU5BSklFUeaJGRs5Y6cOHCTeVfNRaW4yVz9oJqLC3GbV948LzTi/eSDoTtLvukz0y8RjZmKZ0zsE4K1ZKNnxUq3TGak49q+1PtPCzxnC/qdnajnC/XnJEHnK3t2MWetBHruXnyh0Dmz/4oJWybMRRkD685ab57ku7JV3E/pxF/9P48f1vcXUEsDBBQAAAAIAAAAnF1FstYytgAAAC4BAAAgAAAAUmVnZmlsZXMvU2hvd19IaWRkZW5fRm9sZGVycy5yZWdVj8FqwkAURc9a8B8kHyB20U2hiyKCIHaR1pbiiIiJ
#EihJ0dboz1dPRlDCMMy77847c+f8/0lBSUZFzZ4eKTlbe3t+2XGyM9ItVJW6x4f+TrdQl+pH+gxcXTpxzxkzceaLJUNm8lLVK+/qGW/WKcGzYiOzZiUttzOVuLauZF+9QDtbkPfnjeZ+qd9OEiQf+eE75mycwIuzB18oJefWi5gwMWGhyiIn4dmqjlMZT/Ev9/Vw+1ezL1BLAwQUAAAACAAAAJxdpNdt6LsAAAA6AQAALQAAAFJlZ2ZpbGVzL1Nob3dfTmV0d29ya19Ecml2ZV9MZXR0ZXJzX0ZpcnN0LnJlZ1WPy2oCURBEz1rwH8QPELNwI7gyESHqYnyE4IiImjggMzI+
#Rn8+yZkrRKRpbldVd93u358PElI2ZBQcqRGx5VvuyImcm8ybaiLKxDVm6rlqIk7FLRo0jSqVkHP6vDvzyZIuU/0i0YiJeMrYOiL2zfjSs2Cl21ZmqOPaOtP7rsU87xbrd7aj7E/VnzeJdb5yYB/2LJVF2KfuX7vg8CqXcFEbmCfjPt+TzcO9dTr+VgSHDe1w1yNe/m8s8w9QSwMEFAAAAAgAAACcXS6O2ryxAAAANAEAABwAAABSZWdmaWxlcy9TaG93X1NlYXJjaF9Cb3gucmVnVY/RCoJQEETnOegfxA+ICHoJeoogCHuwLCIjTK0k8IIW1s9X596gkGXZnZndYff92qhQ
#qUxGjWp5CpXrDFfrpkpPmClqATJgT2v0CrUAl+CheuoTXXVc7jTTnJ2tDpoowi8ELbQCR1rSh4qpRic8GyW45TABjim9wfurxWrfFuN3Z8LOl+jtS6xn7txSXbR3t/gt7sjcgzsSdq4gywdwGTO+xtTG/Zhp5D76x+D3nc0PUEsDBBQAAAAIAAAAnF31q7vAsQAAADQBAAAdAAAAUmVnZmlsZXMvU2hvd19TZWFyY2hfSWNvbi5yZWdVj8EKgmAQhOcc9A7iA0QdugSdIgjCDpZFZISplQT+oIX18tX3/0Ehy7I7M7vD7vu1UaFSmYwa1fIUKtcZrtZNlZ4wU9QCZMCe1ugV
#agEuwUP11Ce66rjcaaY5O1sdNFGEXwhaaAWOtKQPFVONTng2SnDLYQIcU3qD91eL1b4txu/OhJ0v0duXWM/cuaW6aO9u8VvckbkHdyTsXEGWD+AyZnyNqY37MdPIffSPwe87mx9QSwMEFAAAAAgAAACcXVhv1SGxAAAANAEAACcAAABSZWdmaWxlcy9TaG93X1NlYXJjaF9JY29uX0FuZF9MYWJlbC5yZWdVj9EKglAQROc56B/ED4ggegl6iiAIe7AsIiNMrSTwghbWz1fn3qCQZdmdmd1h9/3aqFCpTEaNankKlesMV+umSk+YKWoBMmBPa/QKtQCX4KF66hNddVzuNNOc
#na0OmijCLwQttAJHWtKHiqlGJzwbJbjlMAGOKb3B+6vFat8W43dnws6X6O1LrGfu3FJdtHe3+C3uyNyDOxJ2riDLB3AZM77G1Mb9mGnkPvrH4PedzQ9QSwMEFAAAAAgAAACcXeMtypbcAAAAAAIAACMAAABSZWdmaWxlcy9TdGFydF9BbGxBcHBzX0NhdGVnb3J5LnJlZ8WPwUrDUBREz1rwH4p7xY0bwUWRgiAtJVpFjEixsQRinjQp0Z9Xz7si2i+Qy8t9c+e+ycznxy01LSsSAx0jCirWzjp6Nrw7mcjWoiQecSO/ka3FrfiEI46tffbi3HPBpW/ueOSchXqFaMa1eMGV
#94LSnnhWc2CpWuVkquKT96T2N1ey661Ub+tG3m/ld51kzT7Ueh7CyQFjGmvMq9W5X/ti8E9JzUr+zD5ErhWnkeJv/X+iub0Jlew87094M0sTnvPuT9KZk9/809DbRtK8Nw8Xa79LXtTJyQ/j5RdQSwMEFAAAAAgAAACcXUMW2u/eAAAAAAIAAB8AAABSZWdmaWxlcy9TdGFydF9BbGxBcHBzX0dyaWQucmVnzY/BSsNQEEXPWvAfinvFLtwILooUBGkp0SpiREobSyBNpEmJ/rx63oiU/oEML/Pu3Hk3935/PVJSs6Khp2VARsHaWUvHlk8nY9lS1IgHPMhvZUtxLb7gjHPr
#mKM4z9xw65snXrlmrl4mmnIvnnPnPSO3N7yp2bNQrXAyUXHpvVH7l8s59Jart3Mj7dfyh06SZhdqHS/h5IQRlTXi3WrdL33R+6dGzUL+yt5HrhWXkWJfw3+QaGavQiU5T/tjPsxShee0+5d06mSffxJ6u0ia9mbhYu13wUadlPw0Xv4AUEsDBBQAAAAIAAAAnF2jWupk3QAAAAACAAAfAAAAUmVnZmlsZXMvU3RhcnRfQWxsQXBwc19MaXN0LnJlZ82P0UrDUBBEz7PgPxTfFSn4IvhQpCBIS4lWESNS2lgCaSJNSvTn1XNXpPQPZLnZOzt7JzPfX4+U1Kxo6GkZkFGwdtbS
#seXTyVi2FDXiAQ/yW9lSXIsvOOPcOuYozjM33PrmiVeumauXiabci+fcec/I7Q1vavYsVCucTFRcem/U/uVyDr3l6u3cSPu1/KGTpNmFWsdLODlhRGWNeLda90tf9P6pUbOQv7L3kWvFZaTY1/AfJJrZq1BJztP+mA+zVOE57f4lnTrZ55+E3i6Spr1ZuFj7XbBRJyU/jZc/UEsDBBQAAAAIAAAAnF2suhiUVwIAAFARAAAyAAAAUmVnZmlsZXMvU3lzcHJlcC9BZGRfQWxsX0ZvbGRlcnNfVW5kZXJfVGhpc19QQy5yZWftlk1v00AQht8zEv+h6t3IH3FwQBxImggEKaig
#VoigyoltFAFxlQ+VCvHXW56ZGolwJTlYQatdz87M7s4+Gu/u3e2F5lqoUK1rrXSkM5X6jG6ltZa6QTPEOqdX0z/SOfYl1jn9Bf1UjxRSHuqB16foTvBZ6YuPuXLtR73QK2b6oEu91hsN9JzvpcZ8B9he6hTrRO+wjfReF+jPXDNmpRkr1sxYq2LOibZjnjDDBo8lqy6wb0c4YZbvRPHV4zeLzXnDmFrf0G8Yca89VY6mJIYrpBnSRD/UV4c6wn+ghKgCdtdXTC/AElNN6kMgVg/pMb5DpB6+Gb2BuvhE+qlPTuKY3c6JvWTPFZ4L1poSXYnuWM+Y4TfJ/8z+ZlZ4tH0isQyr
#WHFDjGvnVrAvi7bQE8/HP8t2btbEufGobeerlrMuIBzBKyaLerQBbUI/ddZdaOauS5GnLsXoQnxsjhwpo60OKj/3xWxX+XnNLLa3HO+256exypATKIZO2DjGVGM99TPACGd8u0gpcdlJYOeEjYso6YHl576Y7SI/x4xZOZ92M05Yp/Jqd5BRLCBbYjfGFXIHKYNkQQ3wyBnToWbYZnh0nOch5WWE54jWsi5sbvMTSuhSyX6nDbMIvwBWCV4pZ6eNsAwd4T3ceV62l+i+snAXf/pbZ7P23Zetv4fs1Zn7zW+tUc39fu856RR92JyppZPOm3O28nM18jdBjvWQ/vd9MdtFdp43
#9OvWZ2YFoa5TSJxg4G/Nwu94OwNm9I3yzE/QwDVTWnsZ3L9WKx95SJm5L2b/mpm/AFBLAwQUAAAACAAAAJxdZM7C3bIAAAA6AQAAJwAAAFJlZ2ZpbGVzL1N5c3ByZXAvQWxpZ25fVGFza2Jhcl9MZWZ0LnJlZ1WPvQrCMBSFzyz4DqUPIC4ugkMRRxcVHYyI2laLkkiq1r68+pFSsITAvecvJ9/PRoWsUjlVKhVpoUxnsFIPedUgM9iCzbFHWsN72ILdso800JDTVy/crS66oqm11xNdozZkZMp1ALuRZbTEnzNVYB7OaE7midmhbzijbjujKX4f9Ba+28XQ9K07+S4oPEiC
#98ULluSMeRc6xlqBlfQ8htcTPLEm8FXwphqHP/2f9n/t/QFQSwMEFAAAAAgAAACcXTkHa5+9AAAASAEAAC0AAABSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfTU1UYXNrYmFyX0Fsd2F5cy5yZWdVj0EPwVAQhOcs8R8aP0BcXCQOIuKiF4SDJ4K2NKqVV1r98/i8RqJ52WR3ZnZ23vu1VqxUgTKVyuVprlAnsFx3WVUgE9iYKWP2tIK3sDFzytxXVz1eWy1XG511QVNppwe6Wm3wCBVpD5bgZbRgP6IrwSyckY/nkT5DX3NGzXRGY/at06fwzSyGpE/d8M+cwoKM2C24kOIc
#0m9dxg63fC3Bc7IeXIKp27tqhq6gElRDNkrnFmjgfvn/fj/+1gdQSwMEFAAAAAgAAACcXZTDBX6/AAAASAEAACwAAABSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfTU1UYXNrYmFyX05ldmVyLnJlZ1WPvQrCQBCEpxZ8h+ADiAg2goWI2JhGRQtPxJ9EgzGRiybm5dXPCyjhWNidmZ2de79WipToqFSFMnmaKdAJLNNdViXIGDZiSpk9LeEtbMScMPfUVofXVMPVWmdd0JTa6oGuUhs8AoXagcV4Gc3ZD+kKMAtn5ON5oE/RV5xRPZ3RiH3r9Al8PYsh6VM3/FOnsCBDdnMu
#JDgH9BuXscUtXwvwjKx7l2Di9q6aosupGNWAjcK5HdV3v/y/7u/H3/oAUEsDBBQAAAAIAAAAnF1P5mQCvwAAAEgBAAAwAAAAUmVnZmlsZXMvU3lzcHJlcC9Db21iaW5lX01NVGFza2Jhcl9XaGVuX0Z1bGwucmVnVY+9CsJAEISnFnyH4AOIFjaChYjYmEZFC0/En0SDMZGLJubl1c8LKOFY2J2ZnZ17v1aKlOioVIUyeZop0Aks011WJcgYNmJKmT0t4S1sxJww99RWh9dUw9VaZ13QlNrqga5SGzwChdqBxXgZzdkP6QowC2fk43mgT9FXnFE9ndGIfev0CXw9iyHpUzf8
#U6ewIEN2cy4kOAf0G5exxS1fC/CMrHuXYOL2rpqiy6kY1YCNwrkd1Xe//L/u78ff+gBQSwMEFAAAAAgAAACcXUGWZyK6AAAARAEAACsAAABSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfVGFza2Jhcl9BbHdheXMucmVnVY9BD8FAFITnLPEfGj9AXFwkDiLiwgXhYEXQolFb2dLqn8dnG4lm85L3ZubNm32/VoplFSpVoUyBZop0Ast0l1MJMoKNmVLmQEt4BxszW+au2urwmmr4WuusC5pSWz3QVWqDR6SjdmAJXkZz9o90BZiDM5rieaBP0VecUT2d0ZB95/UWvp7FkPSp
#G/6pVziQAbs5FyzOEf3GZ2xpAZaRc++vj/3OVRM0OZWg6KMuvFOonv/h//v99lsfUEsDBBQAAAAIAAAAnF3sUgnDvAAAAEQBAAAqAAAAUmVnZmlsZXMvU3lzcHJlcC9Db21iaW5lX1Rhc2tiYXJfTmV2ZXIucmVnVY9BD8FQEITnLPEfGj9AROIicRARFy4IB08EbWlUK6+0+ufxeU1I87LJ7szs7Lz3a61IiXylKpTJ01yBTmCZ7rIqQcawEVPK7GkFb2Ej5oS5p7Y6vKYarjY664Km1E4PdJXa4BEo1B4sxstowX5IV4BZOKMZnkf6FH3FGdXTGY3Yt06fwNezGJI+dcM/
#dQoLMmQ350KCc0C/dRlbWoJl5Dy46xO3c9UUTU7FKAaoC+fkq+9++H/d32+/9QFQSwMEFAAAAAgAAACcXTd3aL+8AAAARAEAAC4AAABSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfVGFza2Jhcl9XaGVuX0Z1bGwucmVnVY9BD8FQEITnLPEfGj9AOLhIHETEhQvCwRNBWxrVyiut/nl8XhPSvGyyOzM7O+/9WitSIl+pCmXyNFegE1imu6xKkDFsxJQye1rBW9iIOWHuqa0Or6mGq43OuqAptdMDXaU2eAQKtQeL8TJasB/SFWAWzmiG55E+RV9xRvV0RiP2rdMn8PUshqRP
#3fBPncKCDNnNuZDgHNBvXcaWlmAZOQ/u+sTtXDVFk1MxigHqwjn56rsf/l/399tvfQBQSwMEFAAAAAgAAACcXURGNkRrAQAAhgYAACYAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQUlfUmVjYWxsLnJlZ+2UzUrDUBCFz1rwHYIPILpwo7gIacVia4tWRYxIbNIfmiYlida+vPplLLV1IS26qCDhkjtz5u/MnXvfXm80UKJQqSbK5ehCkXrochXKNEVTBR0gpciOrsEz0AFygnygXe3xbWvL1p36GmIz1YOesPuw9okRqasAXUwsX5f4d9lN0GVgvlpoYuJ2WJH5NEzK
#0Ocza1/L9X6VXdV0b3XsqGIsAj0SNTKkglSwXDwCtFPjkWN7TISJMQx1aHw+v/0Fbqc6ox+3cKurKY9IdfYN/h5YTeegJbemTtSmNpd+Vv+5rcXNJVps+nIWO8YmJlMy5ztiJUT9ntveBnJrM/8ZWBPPLvkCPZttj33Jb4x9H79irZPbzBvnzWIPYZ2CpX9wFn+L0REv5RU5xpbJWZpsh6rK+kbsCs4ysn9A3iF5y7P62Smv0gHP5jKb3avlN96nsy9UHhvLEvHpUcjkBqAdNOG8X4u8WpZjlTv6DlBLAwQUAAAACAAAAJxdRvqu8LUAAAAWAQAAMgAAAFJlZ2ZpbGVzL1N5
#c3ByZXAvRGlzYWJsZV9BSV9TZXJ2aWNlX0F1dG9fU3RhcnQucmVnRY/dasJAEIW/a8F3EB+gCOJNwYsQKi3WCkYqpUpoo5SAJLBRQ1++9steKMPszDlndn6ufxtKKvbUtDQMWHHgR67hROBX5km1FNXiAe/qQbUUV+IJD4y0Pr3onzwz988HOa8sSUmMOQtjqvbCm+qWzIqMtflClHK2a7B35aQ09u7m1xytOphvYwxcnFyYNTIbucSOM774VuuUzIqCXdxlKDqpBd8hU+9o4xV7HuPOdxvf9u/8H1BLAwQUAAAACAAAAJxdMMTYJi4BAACOAgAAJwAAAFJlZ2ZpbGVzL1N5
#c3ByZXAvRGlzYWJsZV9BbmltYXRpb25zLnJlZ5WSS0vDUBCFz7q/InQtGgWxCi7UxgdSW6y1iBGJbVKDNZUmUfvn1e9OskkXolzuncyZ95l8f42VKtNUC30ol6drxZqB5Sq01AokwJqiLdA93WJfYk3RM/RdbcrntDj3etYL9pUeVeJTeYbEx0oUgc3JE+rEYl3+BYinAbYMnzm2LjIni6v3pgeytjWqcw24LlNsMtPEfHtEu4i2Dqkf61MH2qejDW1rh9fXHm+nRnxDmu9/eh+qr1PdaKwjuApAenAxsVlybmJeTVbdxCUeVdfFGocheUpkv56omrlrO4j0RN2YWhn6K3pR
#R+U2b9tyzuAwotoUGYKd65KKI75/53qdbRfraUvvvH/j3HkX9tcEOoO5Y13oypi5M5vryO3CbcLtoWPffuM4v4TKLf0AUEsDBBQAAAAIAAAAnF3IwcLo6AAAAEACAAAsAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0JhY2tncm91bmRfQXBwcy5yZWfNkc1Kw1AQhb+14DsUH6DYhRvBRf3BVTfWn4VXJCZtGhoSSSyhL69+ualoQVzLcMM9c86cOzP5eH+goCKjpqNlxA0LcnMtbzRszVzJFqJaPOJevpEtxJX4hDHHxiEH8TyyYq1myzMbdYM66LFgSWKu1Cswt37p
#rTPXyAVmeqbea/UDF9jvLnBhfRP1lfx+L4FzvVJfz6PLJlZOzaTqWmPKq1HGdxLrh7qWp9j5EddyNS9yJXe73i/jLhKzpThTdea3i9vIOI2zf8fkX+xhLu7dUnv4mu333fT7+Dn1rbfc6Gf9e9Lhj38CUEsDBBQAAAAIAAAAnF3ArVcwHQEAAMACAAAzAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0JpbmdfQ29ydGFuYV9Jbl9TZWFyY2gucmVnnZLbSsNQEEX3s+A/BD9A2gdfFB/SWql4qVhRipFS29MYDInkQtqfV1eHFJuCRUqYnDN7Zs9lJ99fz4qUaKZUlXJ5
#epBTCJarUKYlSI9ohJfie3oinhGN8BP8Ex2rxXOoA7MzsAvjT/SmmGxPHesRcouMk4NOqDLVu3FeOD/AlhqrtOiqQ0BfpzmZJXUK/CE959wqYzuQe5CYqlPMGefWvAw8r7MDNXcM2GihT3ipVcn0alMcbc093JiyQ+4CpGSL0DoVtQI5vHNqV1ZtplNT4/dp71Sma6wCJMH+1qeva6Yeoc+NBrB8zjG7+tz7utId0ZU+A13qkX19vmNvb322/4lNJdZa+dSNLaO5w241WjW7yenWSjrexb8qrO0HUEsDBBQAAAAIAAAAnF0nDvA4twAAADABAAA2AAAAUmVnZmlsZXMvU3lz
#cHJlcC9EaXNhYmxlX0JpdGxvY2tlcl9BdXRvX0VuY3J5cHRpb24ucmVnXY/fCgFhEMV/18o7bB5AXLhRLliK7CJEstoLu2mjXa1/eXmcHaL0Nc2cOfOdmfN8LElIici4ccJhSsxOvRNncu7q9MQmQpmww0J8LjYRToUbVKnplSlZrOkz1J8VIR5jXNrKIb6yK27ASGzATBMz5qp9IZeLVHNpp9rkmnaxP+OgqVh18NcN6NhVntCWvV21sQsqTEzp+lHrWp1oKta2VLnwdRTz9lChJYc38xfRNDe/V/86K+IFUEsDBBQAAAAIAAAAnF0D7U8O2QAAAIwCAAAoAAAAUmVnZmls
#ZXMvU3lzcHJlcC9EaXNhYmxlX0JyYXZlX0Jsb2F0LnJlZ6WRUUvCYBiFn+ug/yD+gNCLboIubAVJtUJDiQyZbtVIJuho+OfNxy/CYDfR+Hj3cs7Ze773bF/bMTkFKUsq1rQYkPEmt6ZkxUbmSjUXLcUtRuor1VxciE85oeM55ijUM9fcOPPElFvuiejZp9zZI7U+seqEofOvulYk+mUyDzILfedW5g0TLlQSPkX1tw/aS7i3/YsZ6RVzGVIkzHTNzNDm3GcVcqScha0Pp1tzGdsXYbZs7NUzd8S7qDR98WenTs1p/3++v0LqRk33egwZPxr7xGGr/+3zUztQSwMEFAAAAAgA
#AACcXSlNoCXlAAAAWAIAACkAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQ2hhdF9UYXNrYmFyLnJlZ8WQzY4BURCFz1riHcQDTFjMhliISGzIBGHhTsTQPdMh3XIbzcvj6xJiRGylcnOrzqk69XM6jhUp1kKJMqUqqa9Av2CpNvI6gLRhI6KEuKQRvIeNiGPiT32oghVVsFcHe9SsYjk30Z+W1B801RbmouTIDBRqBraij9OAyhAvA/NwTl0U5/gJ+RfOPXRxalHvLT+G/z+nY4u91ugnluFBmtTu6BCjHOB/24xlDcFS5vyx7l34shrwmdUuVLN97+317pW37/7FvzKV
#CCZ9co3r7h0y8okGKDbpHGAb9azP6ytUb1fI3xlQSwMEFAAAAAgAAACcXYRVGTWRAQAARgYAAC8AAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQ2hyb21lX0FJX0ZlYXR1cmVzLnJlZ7WUQU/CQBCF39nE/0D4AUZIvJh4IFWEiEqogRgxBGGljYUlbZXw59W3r7Vy8MKq2bTNzux8O/N2th/vI8RYYQ6LDTLUMIDBgrYMOVJsabmgN+bMcl7DkP6U3pjzFecnOMIxxyEO9DyggyvG3GOCHm4RoMXvBNf8BvR1cUPvGCF9bdxhRPtAlj6JCbkzPoY7jHFJi2U2CeeP/77D
#mNERa7NYVvvVGdsl2VIDQ6KhDrkUWzC+jjPaN1JmjlPp8D0aFeFV6j0zLuHoc7WRpjOxnI77kZsleTffkLssOIxOrqBmnhkHynDKOEP9Ir6X4vplec6oN3Ks1M+ouWF8ixQ/Xrvs2Jbe7VLVkXo0En2pFb58f0LjR8KaSqZ4+QVrpS7sceWMrIQ1W562q35anbWzf/Vp4rlXR7Frcgz1TKXovl3frFjFP8TqLxKqn1LmH3nydgmBKs6lTE5PJE/B86s85Hk5Rs4+neLpT5gFKdD9LHrAV0t3B2Ot6JdZbnV/AmWZe+Y3pN/9g9wd3zJDn1qLDD8BUEsDBBQAAAAIAAAAnF2T
#/x2/8gEAAGIHAAAkAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0NvcGlsb3QucmVn3ZRPT9tAEMXfuVK/g5ULl6ZqofxpUQ/EgKgaQgRVUYUrFByHWDVOhR0CqvrVgd+OHWoXhILSS5Fl78682dl5b7x7c32oWKn6GmmiTJ72FekUX6Zc57rCswUaY42wPX0FPweNsVPsZb3WG56XemHvOr5NW9/TiRKiPfnE/sSXMObYJxoz5mWG4psTn+kHWI/8LtORhtgRNRwTn5X7BlQTaUDUmHw59gEZBswmtjLCs8teIfMR8QUWqM4zoKYxES4+Ba+zCuB8ScWJcXZIoA3WXrBD
#SuaI+XerscHuQ8tZ59iqMGzoI/ETy9XXB1Or+jxFuUKFC+Pn8EHZlbDGxrvTaz4du3gS2yvGzmZUtm7XGUxV+2L1ptojx+DRFY+r9/afqNcjIqmolpW67egzf8I3dGtTqc8/0Ga+y+iDfVIH1Om2p20YHeLfN89z061+Nj3DUr16AAlZcQbuzsn0huhZjfezpnDpc9dEd3r/D+e9zqJrXe/aXrOcc9fBqmL+Pb1my/LwrdOpKPqUW2eHDH3r/AJsXHV/d2sBT1ze00OLDK3anPmldfPMlB3PeXLm7+SB1Vec5y2rzcVNcbe+ZZxC+9f+9PUXeVta4i30WVJTa4xrPE29I9cm
#r/OtakXvbebil8E2mC3CZBufr9+mfYPHZb4FUEsDBBQAAAAIAAAAnF378DFJBQEAAJoCAAAgAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0RWUi5yZWedkN1qwkAQhc91oe8gPoD0pjeFXkhMf2hsi0qlNEXUrGloTMQYxJdXv12pmEpBy7DJzpwzZ+bsZt1XokyRci1VqKaOjGJqhRaaa0XFB03IcvKa3sDnoAl5Rn6thq6IS12486EvfcNZaaAS3o4domE00ZBailaoLgw7w2hKdg8y5e451QnqMYzdTKNPp1zfs1ps0UHfhzvUCEWDfl23fJeuJ9KN2+owzt/wRXfq
#qa8m03wqbfYaw87h53Atq/p+IQ5KGHbrDLz6WuEvBz++mpoRHtiMntJ1/9fbg57ofcdbwP4e2gH3Nn8P7FHPzsmxt1e0U+cvYWJxotu//KSE5VTxU13YswVQSwMEFAAAAAgAAACcXWxwQr4JAQAA4AEAADcAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRGVmZW5kZXJfU2FtcGxlX1N1Ym1pc3Npb24ucmVnbZFbS8NQEITnWfA/HHzSFxHBF8WHWisVL5VWLGKkRNPWYC4lSS3+efXLKIoih5DZ2dk5u3ve38ZKVShRqZVqBQ011RyuVqNKrzA9silRSRx0Q74imxIX
#xHva1g5nXWv+DuAu0bxYF1BO7d+iWLkWymDam1rHoAucHlGWcKVmsAHd0tkc1DgfU5W5m03j2rWJ+4z18O15BCrRP9ul9TpBU3maoBF4rifwlnu9U19nzHeric41UFcd/hN66oD7OmWSniLqBvhcaww/NHPFLZk7S31z9M8ckf7u9hjt7Gsf7XZa5wVTFUSN7t3TBtySiXLvfPRrZ13v/HOjDcpDfFZ+l0T7foWfs2u3D1BLAwQUAAAACAAAAJxdilkH1gABAADwAQAAMgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9EZWxpdmVyeV9PcHRpbWl6YXRpb24ucmVndZFP
#S8NAEMXfueB3CD3Vg2ILvVg8qSBIsbRUkaZINWsb0GxJ0ob64bW/nbRgEAmT+fNm572d/fl+UqpMibwqFYo0ltOSWqFSuXZUbkFTMk8e6RE8B03JM/K+znXBd6KW2YDajZ1f6FUfdEfEK7LcmJbkNVsG6qkn9CRUN1rjFzA5U1IZ64rIm3fGP9K1oR1YHBNSbQ0JSh+YUFL5xL5sUq3y1JTNdKd7bvOsF001IRrzj7EzdbE+1uMmoeL1zunKVDsqQya9EXu4ayxWc3MxujZ0hP4MvLmn+I/a/7QGdkdWHrZVaG7q20xobm2ID7tr6wpf2fskurTX+P0dXybYHlBLAwQUAAAA
#CAAAAJxdFTi7JykBAAB4AgAALgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9EZXNrdG9wX1Nwb3RsaWdodC5yZWetkc1Lw0AQxd9Z8H8o3iNarbSCJyvowQ8U9NAVSZNtDQ1NSbbEIv7r6m+nFenNgyz7MfPezLzZ+fp8UqG5clVq1aije3lN8TUKqrXCcwFaYFXYHT2C16AF9hy7p30dsHa1Y3ukV83grPSiJbw125HDa6IUX0kupwfiJ7xafDWY0x2ekrwZ21vMtVk1/mbDdtrW63ROTEXWnFdUFIiN57Op2dPQekk1huepuoAVrM4UpcGiSsMyrHVXt+yhaZhZ3wvy
#nFGhtT/IdWod/67Df+j+b70uYdSbDrcn4ZjTG0pL0xgRp0uwWHm7lyvqxIiY8QakRU0wHYEZpCCeLD//964u/Iw5Z2AD9ZXoRMfcPV7xHuBPOLv8hOc11hF3n5XCzGx5fB/2i4nl/QZQSwMEFAAAAAgAAACcXSjbu8zNAQAAGAUAADUAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRGV2aWNlX0F1dG9fQXBwX0Rvd25sb2FkLnJlZ6WUT2/TQBTE51wp38HqqT2A4MAFxAFMKyowRKUiqkhVObFTLBIHeZOGfnng57GjJA6ViqqVs/vm/Zt9Y+fP74EKlco010pBkc6V
#6wYsaKFKdyAneAusOXakr/grvAV2if1CT/WMdcB6hd3Hm+uWpyQnUqqlc2ecFmSNwZpupabsKVbEPnHsT9bUUU103SPYE1hz8MKe3Fkr8/rOaQaycK3U+4G+6b0+wP1S1/qoz4r1hv1aCXuM70yf8A71Bd+pLjQAPzfSp0/DoaBqAElsVeDBTBdgu3Mb6p1vXcfl8Ek6fK5gdNiZzXZGN/7U3WZwrPGVZ/+DCq+JaKxMLz33zXquHl169+iQ7fAbU+OJbxDcb8pqdI101GZlreLBHJYos1Yo6JjzpOUYsS+JL13vxr2WYBurPt+6ftTpuVG59yjNHqJQbFZVO5Hd97ir39ne
#ZK7M8JC4+ttINTIek70fGx6lVJ+qkb+XEsYT9rHnX7UTXN9whacy240SI+z13LvqZv/8GhvvnXPr3/p7amoWVJ1tdTlion29Ze7H/6nWJc8F52RPhdjTX5j/lKjcyu2iQ+Nh6z8n8WxSbnm/MgPe0xE1TvQLa+x7N/kP0eYvUEsDBBQAAAAIAAAAnF1qnXsmCgEAABwDAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0RyaXZlcl9VcGRhdGVzLnJlZ72SbUsCQRSFz+fA/yD+gDCiL4EfZCuSXnzLJJqQRcdtQTR2V23/fPV4Cd31SwYRw7yce+6cuWdmPj+GijXX
#RAutlaqqnrwiYqkyJcqJXMLGoAW4qkf4BDYGz8FnOladVtGR9Wdd64Y9TxrpVm0FajKPdMccwLV0D+vUh7vSg4bEexbpoDhDd0z3nODYs0EJ8ZQ+pQancr37eKA31iGZXi9WTw3td1RmWsJ48ge6QDPW6ttJi/1d2NBOz/BcVKmpwXpt7ic6N6+7dvIHvg9xGVBfQvNEs703cCU/fcaQeaxX04i291Bk2uZmkx+YxpTc6Aevp//itXj3roR2/yMv/Zacc7Jfvvkhr/oFUEsDBBQAAAAIAAAAnF2Hzsg1hwEAAPQEAAAtAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0Vk
#Z2VfQUlfRmVhdHVyZXMucmVnrZRRSwJREIXPc9B/EH9AFFEPQQ+rWUpqopJEhuS6qbDtxrph/fnqu+MumAXZFnK9OzN3zpw5d3bf3waaK9JEsZZaqKSuAk3xLZQq0SueGtE5Voxd0jXxhOgcO8I+0p72+e1qx9at6rok50YjNXWlqjz2kVrsVWINtYkO1SN2rr4G+Lvm6YAYguuzAioMyXFWgn/BeoDD0NhMid9ZtTKYsZ44F7KnWGfgdHRvZ6rGMeXphf+yTsldWh8TnRjr9d93eH9BqutZY5j3QJuQOQYrgX/EPgY/wLsd0lcdDnWM8pu9z0BOUdg3tkUq5erWrNuE/P/T
#I8euZ9MV23x58O3hddr4dFCEtWPzCEunTwBeZHMUZX38Fu2Cs5HxanLSJz9kUmNu070nTuHV7Dt/iyd3t6H1kFososvFD7UOslptspa8BY5jrm0lw8jvs0gPFdi6O0tNDdeLB34DXkXQXP5KlT6cArQOCiL1rKfEukyyb86q289TMbAvzmxj+tbnxMMXGsK21fP1AVBLAwQUAAAACAAAAJxdX6BJkv8BAAC4BgAANQAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9FZGdlX0Fkc19BbmRfU3VnZ2VzdGlvbnMucmVnrZVbb9NAFITnGYn/EPGMKnjgBcSDe4mCoLSKCxGi
#qHKuWA22ZbsE/jz027EdQUMhspBlb3Z2z3jOnLPOzx8Tpco0V66NKg001kIrsEq1Sn0HOWE1ZZYzH+g96yWrKfOM+TMd6AnXQz3w/QLs2PGJplqze6BT5jOictBcS7ga1pVXS54z8C9cC2tJ2NHwV3rMjiX4AnzKykzXIAWrhW64mx2nivWWMWNfk0cXE1Yr78/89tLoAGUh7+s2vtJnMxZGVyAJWNX6kIDV3pdY3wClDdOBc/6okV6T0Qdd6Y3OdKSI8QpVEb9HeoW2E12i8UxDXWgCPjZyDs/a7qSwVSC7Xl1uvfrktz2CLWR5YYfPeYa1I2dY28GaiGzr/5yIlzw31jzX
#c9fr1+t+1hFq5ozH3EuwGxhr9gSvYndFUP13/qctf5dFfMfraMfpPuob3bG786s9DMr6MEXOMfBk7sQFLKUrUm596cf8jrjAO7zTz+GNa5/A/bkaFzc+r/efnj4qJ0SsHVFT97x1oWHsw9f10JCxdJXH9FHg+kYPBD9SKw8V26+Tutx3z8rYPZw4+l992en7vbcPzbdpKxXbhbrt1D7Z789ecYYTqljwTJn3czv2t672V2WFT/Uffa7oudAr/797utpEbWWmZozJfwrjzCqK7TsOwWv/t2R78Xf3LVBLAwQUAAAACAAAAJxd/2Gna8YAAABcAQAAKQAAAFJlZ2ZpbGVzL1N5
#c3ByZXAvRGlzYWJsZV9FZGdlX1N0YXJ0dXAucmVnlZDNasJAFIW/dcF3CD5AceOm4KKKxeJfUamURsQmUULFlCQivrz6Od10W4Y7k3PO3HNP5npZknMgpeBERcSMjJ1cRU3JWaavmosKccS7eqmaiw/iNo+0XA0eQn0yYGjPB2tGTOnx7Llm7NlTe2WiGjNXe2HBUn4WmDcd9/omVuaE2J47KuUra2uGOKTZqa/CtKY+NRvv1Bz5oeu9ImTvm27Dl46ZHU067qfwDylPIfHf9evVtSPhW//7zGN4l7FfqR7/97sBUEsDBBQAAAAIAAAAnF0dvPfqmAAAAC4BAAA2AAAAUmVn
#ZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0VuaGFuY2VfUG9pbnRlcl9QcmVjaXNpb24ucmVnlY5fC8FQGMZ/18p3WD6ARrl0JZdKiAsktWFZmzaSL4/fJqXd6fSct+fP+5zzeq5IyIjIuVMSMCPmqFZypeChMtZNZLk8YKlf6CbyTD6gS+hp06qx5sTZzIMdN3Of9MaOmAN7tdSuDaN6v3ojVwmY6mVmUr2J2md3W3d2fpQ5F+/Yvg5DEYpmZuEfCmfprNojen+l+430F29QSwMEFAAAAAgAAACcXWv58mm8AAAAUgEAADAAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRXhw
#bG9yZXJfUHJlbG9hZGluZy5yZWddj00KwjAUhGcteIfSA4gbN4ILEd0JoqALIyK2tcXSSKrWXl79mm6shMCbnzeZfN47ZSoUyapSqUBrxbrAlbrLqYaZo2YgCw60RXeoGbgAjzTQkNNXz9+9Ul3x1Drqga91GzJiJTrB5WQZbdhPmCo4h2a0JPPMbPG3mlG3ndGMfef9BXq3i6HpSzfyrXc4mCm7T14oSI6ZD75jyOsprqZLpJV3575b40u1IDGH+88LNcFfeRxp7P/9e5rsL1BLAwQUAAAACAAAAJxdNYqFIboAAAA6AQAAKQAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJs
#ZV9GYXN0X1N0YXJ0dXAucmVnXY/RCoJQEETPc9A/iB8QvfQS9BAiFGVFRhEZoighhIIW0s9X40Igcbl3d3b2zu583icKSjIqWhoc9uTcVGt4UPNSxRdbCFXCDkfxtdhCuBSeMGKsM2Rg98KClf6ciVmzxWOuGBMoeuKWbMRGhOoIOSgPhDyeUq2lXWqSZ9rd/Iq7unLl0V81snrT2yQgUUy0fbdhxM48dfnVNnM1vSC1SiqukpZvP1Lp5XLpMtPbmtOMqfnqn5/H7n4BUEsDBBQAAAAIAAAAnF2+Ka3tzAAAAHgBAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0Zp
#bmRfTXlfRGV2aWNlLnJlZ3WQXwvBYBTGf9fKd1g+gNy4IRfCIoYQybT8XcuiNlm+PJ6dkBu9nbbze877PKf3+VgQcWbPhYwUhwkHQrGUKwl3kY7USN1FvcNceiI1Un9WX6VMRadIwaou1rb7G7bEmnZw3xkOnjm2RW9iO1NjOe00ff165skbsZPdC813RZe+dlkSMGBEi6a+gRyb+u/SYyjVZyrNZcZCfGJkLNfY0iLlpSKedYl4qjoqz//umG/4u9/a0ktyi23T7O9kiYZoZu+0p2av8ns+L5TXC1BLAwQUAAAACAAAAJxdH9s2FHYBAAC6BAAAMQAAAFJlZ2ZpbGVzL1N5
#c3ByZXAvRGlzYWJsZV9HYW1lX0Jhcl9JbnRlZ3JhdGlvbi5yZWfNkltLAmEQht/roP+wCF52oOjGCDppQaWhlkSGxzUlT7ia7Z+vnm92FRWJoKAYZtl5Z753jh/vJXXUV1MDTRXIU16+nsECjTVSCJLG28EaYHu6xz/C28HuYx9oW7vIpjZMD8HO7X1NdXWJ9vjrIi6DB+NAE2NqGIPLMjC/b6jL46FDbMd/weuesZzyN7Icj2rrBSxUBa4grqhMnb5aRE1gG2MXlFNGRZV0Ql9pkBsqa1jGAG1Z1CxDxP9kGRK6M94s+mY5Mtb/cmyaCmddNnlzxHdqcU2lbCqL8tWEqrAG
#2mLyEX/d+Kt4hjaLCRrEvV/qiswP9H6mazorIGm0Qo85pEhP69iizo6p0nWX521qbVxiPgEX4+nW5uX20rBNJYxhFpUFy8XbKtmdtJciflZzGayN5e6jPL+KslXSQ2p2u4udJWEN7Xp9/HniXO1J7Szh+9oDCWJkBE/IHbtd+79Sd3STr3ZtPtZ3Z7/67j/tYrW2v93NJ1BLAwQUAAAACAAAAJxd7HhI99AAAADKAwAAOAAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9HaXZlX2FjY2Vzc190b19jb250ZXh0X21lbnUucmVnzZHNSsNgEEXPWvAduhYUNz6A1ohgRPCX
#0kipNSTBkMKXVO3La08+ui4IQsMwhHuHOXOT/P68UNHwzpIvWkbck1PotXQE1jqJ00q1VI94dh6cVupGfcYJp9YhB7GnHHPNjVsTZoxJOefBSuyZ9DvrkYwju6WUVls53+pxZHZRddz6bFhJm8eE9fZyJqnUCzF5weufb1+6GaQttm+11ruQuOBDXtBbxYvDSri/LP3up7z9ZUjdfHN/Hr/FlVdr+T090x/Sn3uS0rN2Jf7vbH1vAFBLAwQUAAAACAAAAJxdsN160LwAAACqAQAAQQAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9JbmNsdWRlX2luX2xpYnJhcnlfZnJv
#bV9jb250ZXh0X21lbnUucmVnxY7dCoJQEITnOugdfIGimx4gDkaRJpgkkRH2QwmioEb28tXnwduuY9lzdmbY2fm8Y2UqdFGpp2o5CnXVDa5Wo0ovGBc1A5VgR1v0CjUDF+CpxppQQw1s7zXSQiu2djrKyNNMG8qlj7gHVKREc/ZznDu3BO3OlFOuWrCx7g1cy+vzF3rgm9qseZ8hwT3TiTnts3rsnUFNn+/wI5dHCkMyj9nnN2hLrVG7LAHpIsXwoWUMF1Pu1dyt/5C96y9QSwMEFAAAAAgAAACcXXBPApe2AAAAOAEAAC4AAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVf
#TG9jYXRpb25fU2VydmljZXMucmVnZY/dCoJQEIS/66B3EB8g6qKboAuxougXjSIyxNJCCAUNpJevxhMUEYdlmZkzu7PPx5aUjJicihILj4SLuJIbBXcxQ6mpUC5ssZFeSE2FM+EuLdp6TRqm9oyZyrMjZMYSF0c9ZK7uSpuwkBrgSxuxZiveM8xKE6+ae1Il2hDIU6NCfKk6K0PAb95As3P9iaS9EzlG9TUhM64668EksxmYuyKO2pP8OW36clbGE9MzV31f53NhXS9QSwMEFAAAAAgAAACcXS+ObN20AAAAKAEAACgAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfTG9j
#a19TY3JlZW4ucmVnVY/dCoJQEITnOugdpAeIuugm6CKkKPrFIokMibSQwgMqSD189XmKIpZlmRl2dvb58JUoVSSjUrkceYp1hstVKNMNZoCagAzY0QY9Q03AKbijplpUXTXbO400YWerUFMt5KrPDDVjumhjzVEDrdCGWsuH9yyzxPGK75GOuRCwU6EMPqdPZAj0n7faeuep0hzs/p1ZfPLtbaYGNw0pDG4XLleeMZWi9PAq7W+RuvaTX7W/X70AUEsDBBQAAAAIAAAAnF1QdShRHQEAAGgCAAAsAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0xvY2tzY3JlZW5fVGlw
#cy5yZWedkUFLw0AQhd9Z8D+EnlUEEUXxpOJFEVrQgxFJ000Mpq1kN4b8efXbSYS2R1k2M2/m7cybyc/3syqttNBanbwSTeVUEvMKatQTuSVbgdbgRE/kG7IVeAU+1ZGOOfvas3tJ7A5OwBZqjVMoU07E6wAUePtpvTLrnGhptZ0xG/wl3q6uP+61cYPhDDyo6LGt6avxcn3geWys6mBEZS96J+7gvsH14xwpVZ0pbHkbwDMqFHgdsfg+1QNaclPmx1y6oy9FV+zfWLews6XUVMf4kL3B1uS+jNVTf5imNPxqaifoaDUfp6jwHN226xzqhHNu94z/FGvMqRyZE13x7WxbC13Y
#P9o8Q48p+bjLYNOUuh+3N9vY3eOos4bX/6NLvL9QSwMEFAAAAAgAAACcXb4rzBreAAAAsAEAADYAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfTW9kZXJuX1N0YW5kYnlfTmV0d29ya2luZy5yZWelkF1LAlEQhp/roP8g3W9YqLlBF2FF0icaSWSI5SoLobArbP356tnxRq9jmHPmfd8zc2bm92dEzpIZKypKGgzIWMiVrCn4lrlUzUUrcYNn9UI1Fy/FbQ5pavvshb9yzY05L0y45YEe594T7rx7an3uVccM1a54YiQ/CObRip/W/dAzfxibU6NCvtTn9rB5VUUP2/HQ
#c63Vsywid86RvbU5oaPWJSH1fBcntNS68ok4FbWMMqbmTGU7wTQ5du6Ut5jqILrf/aUfe8v4Uj0zqmJDM05jH9u2qXDxzwq1/wFQSwMEFAAAAAgAAACcXQVjw1upAAAAEAEAADAAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfTm90ZXBhZF9BSV9GZWF0dXJlcy5yZWdVjsEKgmAQhL9z0DuIDxB16BJ0CCuSysKiiAyxlBBCQw3p5avxPxSxLMvM7M7O+7UnJSMmp6bEwifhKq6kouApZiI1FcqFLXbSC6mpcCbcp0NX1aZl+siMuW4OhCxY4TDSDFlqOtJcPKkBG2lT
#tuzF+4ZZy/Em34s60YeA/2yeZiXlTiTuZL7ZjE3WiLNuE3m5ck2EKx7K2fjYDLVfm/wxA5P2V71v8qY/UEsDBBQAAAAIAAAAnF2MFIuVrwAAADABAAAqAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX05vdGlmaWNhdGlvbnMucmVnVY/LCoJQEIa/ddA7iA8QbdoErcJlERW16ERYakqhcDTEl6/+xk0ynMP8l7l93kcKShIqWmoCtqTcxdU0eDoxkdRCqBIOOEj3UgvhUnjGhKlizMjeiZyHPB0XXvL1bqceKRmxuKd6OXaqz5S14rw0x0o9b8or+XvNMdzOsVS9N38p
#fbiLY2MTc9bCjdjMOsaW/xw1Z9sxZC8c242R+Jirtko1J2Shv7VbE+Z22X98AVBLAwQUAAAACAAAAJxdUNCQdvYAAACAAgAALgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9QYWludF9BSV9GZWF0dXJlcy5yZWe1klFLAlEQhb/noP8g/oCoh16CHsq0pKywSKINMd1kSXdhV5P+fPXtRITQQwhxuczMOfeeOcO9H+8DMnImFKyoaNAnZSpWsaDkTaQtm1kV1g3u5EvZzDq33meHXdc2W7EfOOPcO/cMueCKFkfGIT1jS67LpWzCjVyHWwbi/UB6ao7VLlQveLZjwrq7
#RIWlJ0o95PLrXhKujbNQyWSqQEahsOAx3DU5idlGPHkyVa+InqnI14RNDu23inzCQcz2s/Z+VTkNP7WXWiXj1bxjnLk20esyN5+Gv//w1o6qMttEsf4hc2/USseiY170Wr/bMt7qL5rf+xNQSwMEFAAAAAgAAACcXdkHJFztAAAAxgEAADAAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfUGhvbmVfTGlua19Jbl9TdGFydC5yZWdtkM2KwkAQhOss7DsEH0AWRBAXT64HD4IYUJaNiNlEDepEkmjIy69+aRUUZJifququnu7L/1yJnCKlKpXL01SxNnC5CmWqYIaoCSgF
#e5qhZ6gJ2IE7aumT9aGG7S+4b8tfKdSeaE++tubv6cAdot74iPMM+jOUmJ9PpRUVCnP7JXOHWmmpE5632oFlrok74VSAfXzXvErLjWHG5pvB53ct0GuvgQbkZxbv0F87C55+Ukem/P0Idnc9f1ujpR9etevEenZ4LtWlXkwfFb23qd/lDo1bWJdNjXAYEv2YWQTX5yxt6pF6NuPn9Zh3va9QSwMEFAAAAAgAAACcXQgvQr/pAAAAoAEAAC0AAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU2V0dGluZ3NfMzY1X0Fkcy5yZWddkNFKw0AQRc+z4D+EfoAoog+KD6Uqiq2V
#RixiRGpbSyBtIYkUf149O4JSGWZ37525d3fn63NMyYoZazY0ZIyYs5BraKn5kLmwWorW4owH67XVUrwSH7HHvrHLTuSp3HnoJ7xS2Z0xIHc95NjujK5+6aYy9LkdrZHQIvgrnZeyye1JdOMLHnmhz5Ce6r7ngXvP2jW3Vgtdhlxyz1h+FMydLpWuU3Oub6EmoVq+Md+8s2D794Weled3mV78r1Wb1ud4Teffz356GvuXMZWu/tPQJ01uTsJh26vDmf6bmOeMk5jeXxz8TjLlN1BLAwQUAAAACAAAAJxdzdWJp8cAAABKAQAAKgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJs
#ZV9TZXR0aW5nc19Ib21lLnJlZ1WPy2oCQRBFz1rwH8QPEDduAlmIKIZoIioRcURMnJgGMx1GxfjzicdeCNIU1fdRt6v//2YECjZETuypMSZnK7fnQMlZpqsaRFFc4029VA3iQtyiQdNTpZJqQZ9nZ+asGPBKh7Z9xdDeUXviRTVjotZjykx+nJihmR9mR9Mjn76Ycb9dZsJRR+kOhfr9Lhkj+y6lBJWrv8svP3IxzZQs0451X8+dP6T0rc4Ra3tuYkh579Yu/fqs+9H6Em10PHiLfHur3/58rQtQSwMEFAAAAAgAAACcXQItSb6RAAAA3gAAADQAAABSZWdmaWxlcy9TeXNw
#cmVwL0Rpc2FibGVfU2hhcmVfZnJvbV9jb250ZXh0X21lbnUucmVnPY9BCsIwFETfWvAOXQuKGw8gpSCoCCqKWCmCpQ2UBJKIenl1GkSGIbw/ZPLzeR8xWG44HgQyttQ0mgUinpcmhVIjcuKMg3Kv1IiteMaEqTRkkHxmzIKlbp2oyFkxZycVcqX2jbSnZCQHWrV1Us1TnKfOmCiy1mm5q+2aNux+L5dKnLgnq9ZWuU+/aLj89+j9BVBLAwQUAAAACAAAAJxdeig6o2UBAACeBAAAOwAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TaG93X01vcmVfT3B0aW9uc19Db250
#ZXh0X01lbnUucmVntZJPT8JAEMXf2cTv0HCv1hYIHkw0iJEoIfEfB2tMKUWJhJoWRGL86uqvAwflYAKBbLo78+btzJvZfn91NNBIPaWaKpejKyV6Ass1VqYZSIPoAC/Fd3RHPCM6wB/hV7Qnj7WrHfvu9awXODM9agJvzg7JkaivCGxIrlDXautMN+rohJoNkBY5Y9gp/BRuwfqrLlSd+xkrAR0vaQnJM+Fs88VEHkxPyTrKF/qTRcYDFNft1hjsnb1lOSdESjriy2wODop7LEfnuuDGLVUK7XN9U6IFLzRlQ7zcOs4XyCXMpk7N+1BNVXRFVIhYnlwFKpvtcibEu1gRE/V0
#iFWcMZaH1QVP5LP7+rR8TdS+2rRiqhRzeLM9gOFoH33FXmCltebgb20OFapWWTVql20OFbgBqGu+j+3ScddQF7zMFIo7AVjP7vXx15vDav/ocn/L3f3ubbMv/F9f8z/72N5n+11t8r1W6+oHUEsDBBQAAAAIAAAAnF3Ox81+sgAAADgBAAAoAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1NuYXBfQXNzaXN0LnJlZ1WPTQrCMBCF31rwDqUHEDduBBciLt0o6MKIiG21WJKSqrWXV7+mCJYQmHl/M/N575TLKpFTrUqR1kp1Aat0l1cDsoTN6Rx9pC28h83pLf1EI415
#Qw3C3+uqG5pGRz3QdWpDRqpMJ7CCLKMN/oyqBvNwRisyz9QOfccZ9bczWuD3QW/h+7sYNn2pJN8FhQeZ430ywZKcUh/CjjHTLWgJXwV/e22sGYo6uBNNw1X/73dh+79QSwMEFAAAAAgAAACcXYUUoqEVAQAASAIAACkAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU25hcF9MYXlvdXRzLnJlZ42RvU7DQBCEp0biHaw8AKKhAVGEvyo0IEHBIXSJTWzFsSPbJDEPD3y3tiEpIqHTyd6Z2d3Zve+vZ2UqFKvURrUiPSjRHKxWo0otyC1sRlQSR3qCr2Az4oL4TCc65Rzr
#yO4F2I3le02Vo470iNJrxd+Eb0vmB/VCt65Go9R0ocfK0PcdtNaMjgknaL25jXCb9kiKfm2uwiRzy+/ivxpL8rbwS+6nIVPz0JiD4PsF5QKm1RtM3U/p6JXgxoPlqB2zBHcN/b25crqnZnBYou84p/2tOl2TX5m+gN/foWPDW+bObcOBcRqTu7ZZZyCxXs3jCGXxu9dhq1fmZKRLdBurEevc3mT3HM4f46TuX/wOZnif/1Qc7g9QSwMEFAAAAAgAAACcXQsCa5fEAAAAUgEAACsAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU3RhcnRfQWxsX0FwcHMucmVnVY/BasJA
#FEXPWug/SD6gtItuCq6Ky4pUaBcdEdFEQ21SRiXm59WTCVRkmHnz7r3vzp3L+YuSijU1DXuGfJCzEdtzINKKjGVLu9p+yKd8lC3tK/sXHnlyPTBI+5stP2paFhzV9eqgR07BUmynV2DmfOGtEYtygXc9V95r9T0XuE8XeHM+Jn0lf58lMLXukksp0+nHnPgTq9NMZJ4yZkxEZjp0bx98ufM7WnvdNKXYeC751SdjZIYmsWte039v6/n/792+AlBLAwQUAAAACAAAAJxd05KiEbQAAAAyAQAALgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TdGFydF9SZWNvbW1lbmRl
#ZC5yZWdVj8EOwWAQhL+zxDs0fQDh4CJxcCAuQlT0oCLCjwattAQvj/mXENnMYWZ3Znefj5iUjDU5V0oCxji20krOFNyldNVNxXLxgKn6hbqpeCbepEZdVaVimLFjr5k7Cy6ae08nynBsWEo7KCshYkiPCTEd7exKGSnxoNyV4MwzMFZIL4WN+f7vTeS8cZLPX+d3ze2KkL7m/E7/z0rdo8qZ0wmRqefPFyFtaVfLWNOyf37V+P7m8QJQSwMEFAAAAAgAAACcXVcS+j3QAAAAUAEAACsAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU3RhcnRfV2ViVmlldzIucmVnXZDh
#SgJBFIW/30HvID1AaKhk4I9YEsO2wJUi3JBiF1mwXdjNxJc3vx0EIYY7c849c8+9M3+HNwpKMip2NHSYk7M21/BDzd7Mg2ohq+QdXtVr1UJeygdc03VdchFiyZSZNe+seOKFiHvPFbFnpPbIs2pK4o2EhTiWRWx1rfUu7RQF77Z/xcZbuTj9l02ZmP+Ub0NdLC6Ntfj75JPa/zfMWztvJmrM3Ro9hozouw/FN+5dPsL8V07U+nzZI7cm0aftkquM5bvwDxl34dXn1QvVR1BLAwQUAAAACAAAAJxdr2jnJekAAADCAQAAKgAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9T
#dGFydHVwX0RlbGF5LnJlZ42QQWvCQBCF31nofwj5AaUXLy2etKUiXiJVxBRJm0QCMSkxIdofX/12cjC5lWV3582beW9nr38bZSoUq1SrkzwFSnQgd1KtShcyr7AZqAR7WsNXsBm4AI/1qCfWg0a2X8jNrD/Sl3KqPdOK6KrV6Acccbo7hs1BF+vc6V0L3Lba60MrooAzRC1RSlVDbQ1e4ZwStaaZkFni901c4tRxoYZzhZrSX1l9AT+cIsTrzItym9ExzsXdGR455y/o017pw/Snuc/g/I5oJrzF1wSmNb1Yz/ZD/dUpbehzP/tmdXMq3X91+jXRf1RuUEsDBBQAAAAIAAAA
#nF3o0E3enQAAAPIAAAAxAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1N0aWNreV9LZXlzX1Nob3J0Y3V0LnJlZzWOuwrCUBBETy34D8EPEJvYWYhoYyMKWqiIj6ghIYFEkfy8enJFluHe2Znd2c97Q0rBhZIXNRFLEm72ah5UNHamqqmslEes1SvVVF7IY/oMrC6dgC13Mj0NB576fu6dOxKuHO3l7toxCfNtRmknYqFW6MnVxpytxLk25yTycEGjtvJNVTPZPOTU7ENyj5m+o9fX/kci9q6h7/+2Fl9QSwMEFAAAAAgAAACcXfHPn6bUAAAAhgEAACoAAABSZWdmaWxl
#cy9TeXNwcmVwL0Rpc2FibGVfU3RvcmFnZV9TZW5zZS5yZWddkNFKw0AQRc+z4D8EP6Dogy8WH4pGBCmWxlrElJLaKIG2gSRS+vPWk7VFDcMue2funbk7+68pBRuWlGypiRiT82GupqFiZya2WohKccSz9cpqId6IL+lxbpxyEk7f3G3QZyxYyY5IDurMzj84V1t7t4pX7nlwygtzJtZiPSSkdsl5V/Npl0ac8MgdT0wZyIjNDJ3zZt/SXqXclvX/Pyk36iujndh03KcdZ7++Ukbm2vxa1BxUXf7I9yp42DELfzlzExfe1zrYBuaSq7Cfv3Hc1fF8A1BLAwQUAAAACAAAAJxd
#NNCejOcAAADEAQAANQAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TdG9yZV9TZWFyY2hfU3VnZ2VzdGlvbnMucmVnZZBBa8JAFITnXOh/WPIDpBcvLT1VDx68KNhDI8WaNQlKAptI8M+r3z5DNciSZN/Mm3mTdzl/q1SlTLU6NXJayCsHa9Qq6AQyhS2pamqnFXyALakr6rFGeuO86sWeD7CJ6Tf604Fupzn1FlUNWmuHl9Oyd4x8aU4JWGE5HH1HUuSwMYcnQcQ8ngGngioYd2RCyzex2T8we/CTfmGaPmmK2jN103enzLml6MzPgzwnTDXcTKov9MH6K/jhHqLnPV28
#t5yoz+lZW7pEM+73/14O/vHm07Dt6n9zGZpP3p0pMr3bph9P9L0CUEsDBBQAAAAIAAAAnF36KXcu6QQAAPoWAAAmAAAAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1RlbGVtZXRyeS5yZWfFWMlu21YUvesC/QfCi66cogHaTYsuAtuBhdqSYDoxgiowKJK2iFCiStJSnY9ve+55j6NoWbTcCII4vOEO546P//5zI5EsJJBE1pKJI1cSyj3GMskllUeMnGE2wluCd0c+Yj7FbIT3Bd5/kR/lJ/y+l+/4/w1jF1iT4/5Olvgp1QdcQ44EsiKFnDyU9z3GB3KK653loTLE+K/E
#w3xu9ymdiDzbMr+1/P+UmXzBvke5tRxV0glWhqDtYSwGtYm42HmHpzXGUsxN5BIUfTwnWG/mJi0uEznB/pTrVaYmDpMnNBvgqlp9pnxHwHIBnlNqF+D9d1zX1DqQX4lj/VfH9Br7IuxLKEGAkVD+BrrKMaJMPq6KxprWmuFJ7eZBigX1yqmjjnp49mp4NzVz5IPF7tCYjqmbeoEP/gWGbSTOOnG4sSicdmBwahF4uTVG2BlTF/Vql/xDUJ5Z7/VBRXlG5KjavD6Wda63lCgEnond4TIGc+uHyqUuc31vN8rneM/g1T7xXIJSX4wGMsc+lXlFlDQWvpQR/wN9+hEripFvhZvK
#scQefb7G2xio7R+fz2k3tlIn5KB2+Eov/P+13M650PyKUZPTF3zcjfVivkV8V/3Uv2Ki45cUtqP0dkf618xn+Ys5HA5B9aKUOWlBrymyi2trZtiIqZTRkFlNF1ypmmY7e9vravmcbu08UujSzgzNLDKmFSM+94kilxlcq1vCbPVo88Jf0CoqK19XTnfYKwS2eulsyJXGFga3c/kDEf4JuF0gG55Ahws8X+J+grmBDDGrGo/kPWx6g/ErjrxGJUtKXw+5vpCsy98rjGPWuTWjQ9fMaY20J6qn7EiKvFb1Z+0+KmplbJcSplxboKv+pmOm1qXUxnicUpjSYjnjwa/lQ4+doIN1
#6p8L7tadh+4wTO9Q9BJp2cd5to8ISltUWNzaeFf9xuR+3yN6u+zxztp+xUyoCJ7bDjyhrffz3k3f2wU3F3wzxva8xGAMLKeklcFmRZfYlN7w2AWNI1Aw2HtYsy+1egZRf33P/iaAvMZSOpLaTGK6ROOpCa5DnjX6d7y75AkXYw94nmDNA+1d5dAhRuaQUDmMsMaFFT+Aplaese1okx37kKPGDqUwpBcnRMSnvwcWyzctb1QMdGXO+J7RB/R00EbQrIkwo3pWVSI7iIfukkFVtyGldq1ebb8YPqnTrl3Htgy7xn3KfJPb05ln62bGtzm9MKal7uENRd2KbfwXHlpZRePFZ6U2
#1TGV9lnZt32FyXh9PLroSFIiqj2rx54mtt1Qzp2LGkoe54rYdWw+vOP5rN73aAexbPQMFy2dRxwdsd/aB3nzzSFuWdPpqKCH8FkjneKslVblq2r9APTr5499Kspya1fnUD6HeTeTYzxtym6++6hljltV/5iZILQ9Q9EXJDxtGy/oomY8ZMWZsNYrZLbjKzqFKfeta9+GZo1aeMzM5IFSwmxXxZWRw+/IBkbHh1pf2CX1JufqS4mJwk29nsK/qDRVz1pxXDai5/mvNEo1YVzUZTQyVzp9C28uPOJzo+I85WVXjPTEfhFTRPufro+2fr/pEyEmty2sX4TlScHg2P0NqbLaZvZo
#e3Q//D/hr9F+udGhNnOw6WbMKawePZMSl6oX3exUt+PzcwOf9lngjDJV32Obljy09jcccTHmv1Dv/wBQSwMEFAAAAAgAAACcXcWJdcK6AAAASgEAACkAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfVHJhbnNwYXJlbmN5LnJlZ1WPwQrCQAxE5yz4D8UPEC9eBE/iURAVPbgi1bZa1K1slVI/Xn3dVrCEQDIzSSaf90aprCJlKpQr0EKxTmC5HnIqQaawKV1GH2gN72BTeks/VF8DoquOz63OuqAptdcTXa027IiVKAS7sstoyXxCVYA5OKMZO4/UGfqaM2q7M5ow77ze
#wre9GK24HetGVtp5w1ZcyNVUL5Cdd9njqwo9gMfMOWqL9t64sTgpUY25XfjPI438n//x+7nKL1BLAwQUAAAACAAAAJxdAiZj/fwAAADEAQAAKAAAAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9VcGRhdGVfQVNBUC5yZWdVkEtrAkEQhOscyH8Y9pJb8OLF4CFIHqJG8BEj2SDGXXUh7Iq7q/jnTb7pQTAMM1Nd1dPV07/nmTLlSlToqFJOI6XawJWqtNcJ5gk1IyqInd7R96gZcU7c1L0arFvd2H6Am6gmx6tDrVlOkV54V4EqbUFOP1qCU/Nx5O9wuTAO5M8Sj+AS4vD2
#pDuqp8Ye2JnV+uZM8fE9fOpVPfqea6E+PXT0yL3QgLuD1tUbaqwx2jPdzuBHxgyotqJ6Yd5rHGP9n9D0qtOY6MPq+L9Vlrch58u6iPAp8fM/CFoNruG64Bx8sDphkkPq+pqJqZHaoKPNPFHLJny9LtP2+w9QSwMEFAAAAAgAAACcXWYikBWXAAAA8AAAACwAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfV2luZG93X1NuYXBwaW5nLnJlZ02OywqCUBRF1zjoH8QPCCcNG0g1jwY1yIgoM6k0tAf+fLU0grjse9mPs899v5bkFOwpeVITMCclU6u5UdGoTHVzWSkPWOhX
#urm8kA8ZEHn69DqsOHIy07Dhbu6bTuxIObBVO9uVMO7m2x2lSsBMrzBz1pv41ra0O6+su96Q/5/GzlXdRGb2ItqumJ13zkMeMhKR+P2sxQdQSwMEFAAAAAgAAACcXQffW/ttBAAAkBoAADAAAABSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfV2luZG93c19TdWdnZXN0aW9ucy5yZWfdWdtu20YQnecC/QfCL02B2KiRJrAb5MF1lNaIHQuW2yKIgoCmKImwbhApK+rHJzlzdpcUKdIXmbbaQNBlbzM7Z87M7FJfv/wjkYykI2OZSyyenEkoPfTFkshUFuhpYDRCa4y2J39j
#fIrRCO0R2s9lR37B60f5ge+X6GtJn/I8GWK2h7V9fhd1zdE7kABtMy+UzzKh/AifI4xory9dSAipfYbxDnq0HXNM5XmQEODlp/vyIXfA3c+pW3d6hLeO99iK+KlWeZihvX2sMN+JXad6fqKeEWTMl/TF2EkPr5A4hehT2z9gzSVaC/mE8dgi1cZoCBt89A0wuw18xrRpjr4pxtpyAs0Bfo8x34y1C2i15RDrp5w/wnjeDzo6Zr8ZfU1kI7nirAXk+0Slx/ZH7nYL+5jJBWQERPyCduTlbMsz2aV/9/GrQRkXkKwzt+QVPufkRUd+46zl1zIjTiv9E6dcyWNq5sWpp1roU7SS
#7xjpZ7LH994aSKuOhWXjUJrcRUi9q5iu78csshUdE7lDWmCiMvNa1+YL7Zug52nqa/VhgH0ltjeLrUk608XZkPPDlAXxf4YFDeaqgd3fFD0HWHvFnQfENfO92/Mn5KApc+vZtejdxSN/YH1SwDmhlgDY5NGsijCfnwu0Z8yxcUm23jTeDx91+2tGnbHn2KKsNvVqiTBTE1crjUfmZDZktcxU2RYZkdidxGlkfe8eXK9C3VbHc7xfQMevj6DjxSPoWKfGOI6+Zg5za1c5O0JL+dclZ/J14f/B1eVaWtyjZvqAMTjj2neV1joWLyN927V3yxnLOcIjEguiecRs4RPzLi2IWIU9
#4plZZU7W6j89kynCV9xRmJ6Re2mdMZ4bEt2EZ++Z/e7es2qcyhs5h4QD1MdGLX78y+prUooioD5o0GaTa4Z2ZZZx1Dtjxk81C+6T3xc8IXjAW/ekOHfs7cbHr81X2rucbEzcO5uaBYvqYfcB+aVnJSMhIK9H9iyo94hMsmNhq6RqHtjz5abxXa8OGubqirztapuzbJ2q0eQ+65V5au8gdUuuqj9bJf7eSmvJ9fXoCdm9fGM5gTTPcsJlwVh+3jhvqqOpXVKj8rJ3crnsHL0+WzslyJVVrXrPB1X3EOeBGa02dclUpCEzcmTl5evTnE+n+iXPl56Ag31K13nHHL2s1L95D5+k
#VqpFi9QTp2Cx8Y1GUz2e8HPnkG3uaWCfrHWujZlNo7Tezfshzl1FdIv8+50oX9qz1ZSxZ2aYel8XxvWfmx4m1yzjcVZA4/5Z50977ii/M7unS6s3kL7lpsfbu09m9TbO8kOwq1mKijllDa2H3NNUV1XfEKvMqtsi+AH4vYWe97D1GIw6hMRj/D7B9yHGjsCJRinbmpA9oL0REb+t9QNGY/GO6izOx5bOmTAzqtVNympRR8h111u5WyrTPDnLcsTNfNut4NvE+s75IpJ/Lev0H44LejXhzJuempY/635czxTzq/OIs3f12aXa2qzAoGVtvymzGmy/AVBLAwQUAAAACAAAAJxd
#v/NaSyYBAAB6BAAAJQAAAFJlZ2ZpbGVzL1N5c3ByZXAvRW5hYmxlX0RhcmtfTW9kZS5yZWfVk0FLw0AQhd9Z8D+E/ADtxYvgQWxUUKm01h5MkWDSNKiJJNFSf7z67USh1kqNF5Fhk8zM2zdvZjevLyNlyhWr0EyVPPWVKCVWqVapOZGAbIZX4Hu6JF+SzfBz/B1tqYNtasPWlaa6BTPXtR7BNegQjkQTRcTu4Ao1UE+HutBI+9QMiJzBeQO6AF+AdajP6kIdsL/EEqL1kpYQtimRe5bDnr9nXS6iaqZnImNT6VP1Aas0NI2nZFN21wscvvaoPLO+Y+1al4vW8Azo1M3K7Wm4
#ql+z/fX8+mRzeHN42k7KN9aUGxFRL+Z9rBPqDeFdpXa13q+K12lePvXvzt3Ttp54ru/GIWv7EwIdcQpdNPXwupZxnXXsa0LP7e/Af5nTT3tqO62P9QZQSwMEFAAAAAgAAACcXbk/+csdAQAAXgIAAC0AAABSZWdmaWxlcy9TeXNwcmVwL0VuYWJsZV9EZXNrdG9wX1Nwb3RsaWdodC5yZWetkUtLA0EQhOss+B+C94hEI8nBkxH04AMFPThBNptJXLJkw+yENYh/Xf2mE8G9eZBhHt1V3V3d8/X5pEJLTVWpUa2O7uU1x1crKmiD5wK0wKqwO3oED6AF9hK7r0Mdsfa1Z/tZ
#r1rA2ehFa3hbtiOH10wZvpJcTg/Ez3g1+AKY0x2ekrw521vMtVkBf71jO7X1Op0TU5F1yispisSmc2xqDjSyXjJN4HmqrmBFqzNHabSo0rAca9vVLXtkGhbW94o8Z+r+Q49/62gNI+z6aM/b8Rtv6CntNxLidAmWKrcVX1EnRaSMNyANaqLpiEw6A/Fk+ZnSu3rwc34zBxtqQLenOuHu80r3EH+Xs8dfe14THXMPWBnM3JbH9/FrVt9QSwMEFAAAAAgAAACcXXbJZPTJAAAAcgEAACQAAABSZWdmaWxlcy9TeXNwcmVwL0VuYWJsZV9FbmRfVGFzay5yZWddkMEOwWAQhOcs
#8Q7iAYSDi8RBcHRBOPhF0KqGtPIX5eXxdQWpbLbZmZ3Z3f7Px1yxEgVKlStTTWOFiuAyneV1hxnSjUEpuKYZfU83BifgthpqElVVLBfa64DmrpUu6N5qx4xQO63hjsxymuDfUeVwnp7TiJlb6hT9u+dUvs6pj9+bPqFfvsVx6U0n5qem8DA9vFc2JEwOqZ2moIwLN7Z3AHslC8/JPBO+Z6LYG6Fc2l/V/3xDu+rD1dUF5bY3UMfe4xet79sU+QJQSwMEFAAAAAgAAACcXcn8U00pAgAA1gUAAC0AAABSZWdmaWxlcy9TeXNwcmVwL0VuYWJsZV9MYXN0X0FjdGl2ZV9DbGlj
#ay5yZWeFVMuO00AQ7DMS/2DlAkhhBQcuIA6rFRIScFke0QojZGxvMsJ4orFJyM8D1TU9foUVsuxk+lFd3VMzf35vxEkrlXg5SieZXEstW9g66SXICZZX8DqsPNaZfII/wOuwbrF+JhfyBM99ucf3BWwb2SFKvaU0iCzlO6tsYenpy2iNCF5u8S3sDfIT1naIL2SPJ6IUyE51Hb8JrYevQ5Vv+FWWD+nR+MSpBG7Ao7x64GlnO2Zl8gO+hthaSfGOi6l4eDTzkaxZ7YR1ZNQYlnLfM+4x0PaGod7UQ23cOtT1VmE78Eud/I/Lmni6zlDXI/qBVdFuDjYNP5t9ZNfBF2deMcah
#1hit3oYR/cAmcZsySFXVWnCWCeEWX51ynFcLXcT8hPIBmI7ecKYx5R6ZaiW167QiT923lnnn2pn26MjGW7erMz5jfsN9H7VRsGtn05t2u5p4Y0+Z3Fj/Jftfcuitv7jf2kdlCkm7cmJGvZiYcgtE3uJfZspaquMuXUasYJEFWfz75Cx3ZUPOO8uM+6OIBc5SQ/brSf1zhY+6qJi953RPM/13rJ7+7yze8dwnNan1wLslMYuewDPhOaWaHceou89+UsfFcCd9ltfyBvfYjXyVj/Ie/67xzcG4BofCTlwOm95FPZWte5jLO6LpvnTmy2V+Y+ZyNbtZ5vdjjlq/OBPPiADLJXIP
#1E7J+X4hx5W8NVVeTtR4NWhrJS8ReyROJc95547P06FXff8CUEsDBBQAAAAIAAAAnF3wOQbe7gAAAI4CAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9IaWRlXzNEX09iamVjdHNfRm9sZGVyLnJlZ92QzUoDQRCEv7PgO+QFIvkxkRzjmqBoVojiIo4ESaIs6G7YGDSIr65+O55y9yRDz3RXTVfXzPdXRk7BgpI31jSYsuRJbM0rFVuRkWxuVVo3uJGvZHPrwrrHAS3XPnsx7mhyyrldt8y44JKEoeeMiWcid0YqG7iSG3NNJj6NyETVueql+iWPzgzs+gsqbLxR6aKQ33UTVHln
#xXP0WjO15taekhfxjR2/aMqDyFIPK7O5WeDDV5xwzJEqLbp6axoJHQZmh3IJfbOBbMeo2bF4256e6Mi9bd+QT+7/5D+y+Oq+M7pOTK0W0el//Kc6fgBQSwMEFAAAAAgAAACcXeXshE0qAQAAeAIAADAAAABSZWdmaWxlcy9TeXNwcmVwL0hpZGVfRGVza3RvcF9TcG90bGlnaHRfSWNvbi5yZWetkk9Lw0AQxd9Z8DsU7xWtVlrBkxX04B8U9NAVSZNtDQ1NSbbEIn519bfTiuTmQYbN7sx7M/NmN1+fT8q1UKZSjWp1dC+vGbFaQZXWRC5Ac7wSv6NH8Ao0x1/g97WvA2xX
#O7bGetUczlovWsHbsB01vKZKiBXUcnogf8qpIVaBOd0RKaibsrzlXJtXEa+3bKe2XqdzckqqZpyiokBu/D6bmj2NbJZEE3ierktYwfrMUBosqzAsxdtMdcsamYa5zb2kzpm6/zDj3yZawai2c7Tv2/Eab+gp7DUi4nQJFju3FV/RJ2bEijcgDWqC6QjcdALiqfJzS+/qwU95zRRsqAHTnuiYvc8p7kPiXb493tpzmuiIfYAlMFMzT+zD7iqjX1SY6dT+jl87tI7fUEsDBBQAAAAIAAAAnF3O4H5EtQAAADwBAAAnAAAAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX0RyaXZlX0xl
#dHRlcnMucmVnVY/NCsJADITnLPgOpQ8gIngRPPlz0ouCHlwRsa1dlFa21dqXVz+3oJQQSGYmk+T92soqU6RclQoFWinWGaxQKacaZAZr6XL6QBt4B2vpM/qheuoTXXV87pTqgqbWQXd0jdrgESvREeyKl9Ga+YSqAnNwRks8T9Q5+oYzal9nNGHeeX0G377FcOlTN/xzr3Da+4tCdqXeYQpm9YBbkCXRzM9Bnf841JhtlXeINPKf/WPw+/KbH1BLAwQUAAAACAAAAJxdms9gulkCAABsBwAALwAAAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV9HYWxsZXJ5X2Zyb21fRXhwbG9y
#ZXIucmVnxZRtb9NADMf9GonvEPU1ha7ioYB4MXUBqnWs6rpViKCt62Vrta2ZknRthfbVB79zL1kSniYGQqc2Z/tvn+9v+77eDGUqMzESyUIS8aQvoZyiSySVWFZofKxTpAjZkwPsMdYp8gz5mTyWBuuhPNDfa3TvsRpwnryTkZyzQhdr7fMB7RWYU75pHqmHNANpo3ySiZyxX8mhzDltfWagUU/AzYmZIu/JrryVgQxlk8x9NDvEG4OOwEdgLap8x0Da+MesEG1auVFAnDnfXX5jLJ81n1p+p/KNfFnKJVKk0WJwb/jFyqEH0rAsH9ucuU9sm/E6qwVWiws0n3OkRO+ZOE0X
#ZEe2VPqCvqXrOXyHYOswHsoGGdblKbsmcl1eYhmBqaMx2AzaJqgm+5a84P+abJ7AvUf0ldY4lAsq2GHfU5Zm6jsgS1ulC6Q9bjhSLgaacagxUu0VHz4OyXIIX32+1mJv3NDdCVxkfXH3ilb5qbJT5OZvMpNV+j7M2Pobcrf9YOSVTkZxFadk03XHEXEm2pvVeTnSibkszIidQo+OnyrG+67/PLiLkI2Tit6JPEKz0FmesCsz7ym/aX6G0TdgJMd6knE1tJ3sy0dq2KXibe7QZb/Dt42tAzP+P5rK6k0D5e9K34yxZhi4dyV7R4Kc1zKrWZ3bWEN8z9T7QDHz39Zww3lvldi7
#q3cjf022dRb64CL8q16tH57Zwfbr+MYh1694T9/XiXuV/vfLU3O5DcAs3Z1rP+39W/SKuocOPc5rdozXMkftaxf8ST2zitzis+nO8rvPa5DNu/19A1BLAwQUAAAACAAAAJxdxjDDq4gCAACaCAAALAAAAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV9Ib21lX2Zyb21fRXhwbG9yZXIucmVn1ZVbb9NAEIXnGYn/YOUZSkpCLyAkojSlVUNbJWkjhFGaxk4TNcSVnasQfx34dux1HKuCQEEIWWvv5czuzJmz429f2zKUsXgSyFwicaQhvtwwF8lEQlkyU2N1yChg7Mgl6yGrQ8Zj
#xi9kS4o8j+WRtlfMHbHqgTO9QD5pL0afSldmrN7wnaR7nDMagzL2H2Qgt/SX0pEp58SnubpfH9xURli60pQzOZSWtKWCzzVm3rFfD3QAPgBrUOvRuVLFPuTxmZ3kYnHZZ8r3jNZj5aP6U0ijsbHUZCF3eBHoPqFsg3lNC5U5Bx89HhP7CeddsK/xNvZozqrBuerLiFGkMUbJTB3ksRzo6DMWe7IrZSlxRhHUU7mWHdouvTJvDz/NXA9cWXv7oAyixEyf3OxjV5IvePNMfVqd0IGvprzFmy7RDNLoDvmONN5Qrfr6njEubMjH8/+EjxnvJjozSveJZIuTIrRoFGPU6KGuQBVr
#omwSY1d10VKPfd1jojemBo8dvGyjnQZfy3YxYbCQ3o7N1Z3nJ89Olps/yUys+jeawV9Ti9XHQzg1yvGI2mjJk5daWbJPtspUEl1dsc9Ab/iq3lxpxbnL1BhTvxz8HeKvr1VtXbUOLGSVn7WO5Akzc62CA3rr2XI0J5P0DE+rZxduRxpxnHej/pq8h8k6KqnifV1ZrdA/gqVTrWF/o6rlI3WVuZnW3J566CZ12dZhN2XU8mlrYZV5H6tbtbsEP+Lsn+VtO7E+WONtU+tiWndO9OY0wAXY56327j3zmLUf7+8lyPjPd65/pkFSw/51nbJ3qsX6Iom5cI/eV7glufYTXC/N1jW4
#RYq60Mz/TiZtLlZ4e5etZw+5+/Z2m/YdUEsDBBQAAAAIAAAAnF2/igqb6gAAAI4CAAAmAAAAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX011c2ljX0ZvbGRlci5yZWfdkMFKw1AQRc9a8B/6AxXbaNClFEXRVqhiKEaKSRoJaFJSixbx19WT56p7VxImb+bemTv3ve+vhIqagoY3VvSYsuBJbMUrLRuRU9nKqrHucSffylbWtfUhe+z77bIT4p4+51w6NWPOFdeMOPGcM/YcyV0wkU25kTvjlkR8GpCxqrnqjfoNpTtTtv2lKqztaHVRy2+7SVV5Z8lz8NoxnebGmYYX8bUTv+iE
#R5GFHpZmuVnKB5F7yhBDjom9SUEml5sdiGb++xwxEB+Yxc5GYpFYZldpXtj/ycOfvEcSbh2HDUO7mqD+P9+pix9QSwMEFAAAAAgAAACcXQX5ArJaAgAAdgcAACkAAABSZWdmaWxlcy9TeXNwcmVwL0hpZGVfT25lZHJpdmVfRm9sZGVyLnJlZ8WUbU/TUBTH/69N/A4Nr0U3AUWNL3CrujBkgQEx1shYi2sYlOyBbTF+dfV3z27LVg0S0Zibpvfc8/w/D9+/HSnVhWJlmmioQHtK9Jm3oUYaaMZLCDeFyqADHcIfwE2hL6A39FAVzn3ds+8Fb2/hxsgF2kUmUR2NVFf2Mtd6
#pw50iqcOlnNbLSgn7+x8UE9n3Gf6pDH+5l4js3uK3Fh9NCPt4+O12jrSFrGHvOxgr4t0hnyGrJNazjJSDf0BJ+F1VMopws6Yv4u9C+ejxbNSZFXOKdRUl0STmb0Bki/5BoZjQKQxx2GyjdcDrLuY53FN4Dq5yCLqQw0t06F/aSLZwJOjvoBxVZtQG3CecFa1zn2N425r8J9ye6ZX9rqqx5x15EP+If8qOIXofSWaR0QeYH1mdU50ThUb3FuGk8svBtPM6nQOtU+GHUOjbREnZmNk/RLqDTWqg/EuVN04LuOK3U7BIu+N29e0jE8ZnUVs/iYyea3vgoyrf0zsrh9iPbfpWDyL
#k7Llu+MYOz3rzp9n5tim5nJhTtwsBsScgkpiE7rcgQHoZdCxpxa1h3rAy8QmusdtGfvAEB4VPmLbBB2dmKfYV9H1cqj3VLFJtDWyaHLf4V+D1wCb8B9NZjnTyBC8sr3RtQgjv1vyXRIVyJZxzWtdg5+gfWb6h+j1ieF3dax67foSfrfVrhQ7ZdvmYQ+5DP2y1uYvfTbg3Ww/9pLzbd6yLdvzm+l/b58VH1sbX1Of88oN/X8tP6P2iZfvFlU7QW9aSB1YJ/xJRfOaXMvnM55HeJedkE+9+34AUEsDBBQAAAAIAAAAnF12AnfsFgEAANwCAAAoAAAAUmVnZmlsZXMvU3lzcHJl
#cC9IaWRlX1NlYXJjaF9UYXNrYmFyLnJlZ6WSQUvDQBCF31nwPyz+AO3Fi+BBbGxBSkCrPbgibZJqUBrYpNb+efXbKULSCiqyTDbz5u3Mm539eJ+o1EK5Kq1Uy+lKhR7BajUKWoMkREu8Ct/plnggWuIv8I91qB5rX3tmd3rSM5y1HrSEt2F7chSaawr2Qi6va6W60FgTnVEzARmRM4Ndwa/gRlZXndc55wOrAG22tHjyLNlTLCNyb3oOqFTAHVO7RtmMPRgW9wy1M06/wTvFgnXviOUsp6EuqXlD7qh4o2plJwvDvtO8q/on3b6jx+lIr3x3NXZ7GIHFW438xiaXaMCt96mf
#4vUtErvo2d+c/v4+pe2e/z+ldl/tGf2m1zilnCrxLeY6sZfXXl/9RfsEUEsDBBQAAAAIAAAAnF2vjorK0gAAAIoBAAAwAAAAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX1N0YXJ0X1VzZXJfSW5mb3JtYXRpb24ucmVnXVDLCsIwEJyz4D+EfoDowYviSQQ9eFHUgxEpttWgbSVJKf15dbJURQmBzGNnd/N87GBQIEGJGg4KK6Q4k3PwsGjIzKgaopJYYUvdUjXEBfEQPfR5uujIHZObU03oU6joTKWuQIxcuFj6KdzpOjG3oh54I3keF0Ghf0zF8x3qCvpC/p76lbjB8ZPuoKVf
#xooKN9ZorDlfxlctKSmZpfSz5F2rafxurzGVaaz083+7hsz3TAeZJfpsumknWdCXyU/ldPq2MsKErlr4BCP5r+8ZSNYLUEsDBBQAAAAIAAAAnF3NQc4kyAAAAFQBAAApAAAAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX1RhYnNfSW5fQWx0X1RhYi5yZWddj1FLAkEUhb/nwP8g+wNCiF6CHkTsLQKLfGhFNNdtUHZitWz/fPnNCElxuTDn3HPPPfPzPSXQsCJyYEefCRW13I49LZ3M2GkQRXGfZ+et0yBuxNdcMrB6XOR+4Y2Nmo45H+pO6lKPijULua1eJY88cMcTU4beHMvc
#6/mqOqqPapPqb7qSkfutVcnu/2UpdfniXf+YFa3M0N1PrzY6V75nOWPhrVOOYIKFDpt8p1af2MQtTRcySk4Ft24fsvOKm/zjc139/j71EVBLAwQUAAAACAAAAJxdtO4uersAAABIAQAAKgAAAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV9UYXNrdmlld19UYXNrYmFyLnJlZ1WPTQrCMBCF31rwDsUDiBs3ggsVl25U6sKIiKa2KKmk1drLq58pgiUE5v3Mm5n3a6NMTiflqlQo0lJWZ7hCpbxqmDlqBsrBkWJ0j5qBHXiovga8rjrhb5XqgqfWXnd8jduQYZXoAHcly2hFf0JV
#wXk0owWZR+ocf6MZtbczmtHvg9+ht3cxbPrUjfw8ODzMhN4HExzJlnoXduwxPQ2Za7SCfWMyLHhKfhludbjGdFQh7aRRuPL//S7+/g9QSwMEFAAAAAgAAACcXfx92bbnAAAAgAEAAFoAAABSZWdmaWxlcy9TeXNwcmVwL0hpZGVfZHVwbGljYXRlX3JlbW92YWJsZV9kcml2ZXNfZnJvbV9uYXZpZ2F0aW9uX3BhbmVfb2ZfRmlsZV9FeHBsb3Jlci5yZWdVkO1Kw0AQRc9vwXfoC0SstbV/a0xRtBVasYhbSrBRgjUpiaIivrp6GopQltmZO3c+7u7vz4ycgiUl79S0mJDx
#ZK7mlYpPM4lsLirFLW7lK9lcXIi7HHDo2WevsXsizrm0644FV1wTM9AvGOljuQvGsoGp3JAbZuYnTWbk1Aenl84veXRnYFdfcMKbFZUqCvldNcEpH6xZNVo3TOBMX/Pc6F+Lx6S8mJuKUrdl25pV8+7UukxVpXi5nR34MtPVTjly/4kn8sWJaGh0rP42PaMBHfrGkT6xo2dV7N23M/bu8M38/6c29gdQSwMEFAAAAAgAAACcXTmL1duzAAAANAEAADYAAABSZWdmaWxlcy9TeXNwcmVwL0xhdW5jaF9GaWxlX0V4cGxvcmVyX1RvX0Rvd25sb2Fkcy5yZWdVj7EKwkAQRKcW
#/IeQDxBBbAQLETttVLTwRMQkJig5uagxP6++XEAJy8LuzOzc3Oe9VaZckaxKFQq0VKwzWKG7nCqQGWzGZtkDbeAdbMaesw/VU5/qquN7p1QXNJUOeqBr1AaPWImOYFe8jFbcJ0wlmIMzWuB5YrboG86onc5oyr3z+hy+ncWQ9KUb/tYrHMiE2ycv5DjHzHufMdTcJ6nRVGv0ocawpb+MNPI/+tfg97u6v1BLAwQUAAAACAAAAJxdT2raRrMAAAA0AQAAMQAAAFJlZ2ZpbGVzL1N5c3ByZXAvTGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fSG9tZS5yZWdVj7EKwkAQRKcW/IeQ
#DxARbAQLETttVLTwRMQkJig5uagxP6++XEAJy8LuzOzc3Oe9VaZckaxKFQq0VKwzWKG7nCqQGWzGZtkDbeAdbMaesw/VU5/qquN7p1QXNJUOeqBr1AaPWImOYFe8jFbcJ0wlmIMzWuB5YrboG86onc5oyr3z+hy+ncWQ9KUb/tYrHMiE2ycv5DjHzHufMdTcJ6nRVGv0ocawpb+MNPI/+tfg97u6v1BLAwQUAAAACAAAAJxd+SEYvrMAAAA0AQAANQAAAFJlZ2ZpbGVzL1N5c3ByZXAvTGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fT25lRHJpdmUucmVnVY+xCsJAEESnFvyH
#kA8QC20ECxE7bVS08ETEJCYoObmoMT+vvlxACcvC7szs3NznvVWmXJGsShUKtFSsM1ihu5wqkBlsxmbZA23gHWzGnrMP1VOf6qrje6dUFzSVDnqga9QGj1iJjmBXvIxW3CdMJZiDM1rgeWK26BvOqJ3OaMq98/ocvp3FkPSlG/7WKxzIhNsnL+Q4x8x7nzHU3Cep0VRr9KHGsKW/jDTyP/rX4Pe7ur9QSwMEFAAAAAgAAACcXZRPuzqzAAAANAEAADQAAABSZWdmaWxlcy9TeXNwcmVwL0xhdW5jaF9GaWxlX0V4cGxvcmVyX1RvX1RoaXNfUEMucmVnVY+xCsJAEESnFvyH
#kA8QLWwECxE7bVS08ETEJCYoObmoMT+vvlxACcvC7szs3NznvVWmXJGsShUKtFSsM1ihu5wqkBlsxmbZA23gHWzGnrMP1VOf6qrje6dUFzSVDnqga9QGj1iJjmBXvIxW3CdMJZiDM1rgeWK26BvOqJ3OaMq98/ocvp3FkPSlG/7WKxzIhNsnL+Q4x8x7nzHU3Cep0VRr9KHGsKW/jDTyP/rX4Pe7ur9QSwMEFAAAAAgAAACcXYgGlbe5AAAAPgEAACkAAABSZWdmaWxlcy9TeXNwcmVwL01NVGFza2Jhck1vZGVfQWN0aXZlLnJlZ1WPwQrCMBBE5yz4D6UfICJ4ETyIeOxF
#RQ9GRG2rRUklVWt/Xn1NQSkhZHdmdnbyea+VySpWrlKFAs2V6ARW6C6nCmQGm9Hl9IFW8A42o7f0Q/XU53TV8Xejsy5oKu30QNeoDR6JUu3BrngZLZhPqUowB2cU4XmkztE3nFE7ndGUeef1Fr6dxZD0pRv+uVc4kAmzTzZYnBPqrc8YsivSErwg68EniJiqM4Ya85beI9bI/+1/Br9/1vcLUEsDBBQAAAAIAAAAnF0lwvtWuAAAAD4BAAAmAAAAUmVnZmlsZXMvU3lzcHJlcC9NTVRhc2tiYXJNb2RlX0FsbC5yZWdVj80KwjAQhOcs+A6lDyBevAgeRDz2oqIHI+JPq0VJ
#JFVrX179miJYQsjuzOzs5PNeKZfVUU6lCkWaKdUJrNBdXhXIFDanc/SRlvAeNqe39AP11Od01Ql3rbMuaCpt9UDXqA0eqTLtwK54Gc2Zz6hKMA9nlOB5oHboG86onc5owrwPegvfzmJI+tINfxcUHmTM7JMNFueUehMyxuxKtAAvyLoPCRKm6oyxRrxl8DhqGP72f37/rO8XUEsDBBQAAAAIAAAAnF1TI/TLuQAAAD4BAAAuAAAAUmVnZmlsZXMvU3lzcHJlcC9NTVRhc2tiYXJNb2RlX01haW5fQWN0aXZlLnJlZ1WPwQrCMBBE5yz4D6UfIHrwIngQ8diLih6MiNpWi5JK
#qtb+vPqaglJCyO7M7Ozk814rk1WsXKUKBZor0Qms0F1OFcgMNqPL6QOt4B1sRm/ph+qpz+mq4+9GZ13QVNrpga5RGzwSpdqDXfEyWjCfUpVgDs4owvNInaNvOKN2OqMp887rLXw7iyHpSzf8c69wIBNmn2ywOCfUW58xZFekJXhB1oNPEDFVZww15i29R6yR/9v/DH7/rO8XUEsDBBQAAAAIAAAAnF0QQJ3FCwEAAPwBAAAoAAAAUmVnZmlsZXMvU3lzcHJlcC9QcmV2ZW50X0F1dG9fUmVib290LnJlZ4WR3UrDQBSE51rwHZY+gCjUG8ULKYrSako1hmKkRJumgZqVJDX4
#8uq3p8W/G1mW3ZnzM7NnP94Tlao0l1enRk4T5SrgGrWq9QZzRrQEebDTHfGaaAmuwIfa0z5rVzu2j+HGZOR6ZVfUOWVaW/0zt5bKJ7iQETQybq0pZ1pwy01lrRdUM8Mh1mlJ3QrkTLugc06GM/dB914XGuJ1qplGijTQKedMV5wDYpe6Jprqhti5bpXAT4wZ42xlrkpTS6kJqIZv2MFVqt9z+ovjH35TOsd6MFc9VD148/4w20dOD0pspks8el5T2GsiOsZ020y4pxO4zuY+15FN+XsdbPsHrQj1dvsj/9X1v37qE1BLAwQUAAAACAAAAJxdFmSvWMYAAABUAQAALAAAAFJl
#Z2ZpbGVzL1N5c3ByZXAvU2hvd18yMF9UYWJzX0luX0FsdF9UYWIucmVnXY/NagJBEIS/cyDvID6A5OJF8CBibiGgQQ9uEI0bMyg7Yf2LL6/5ZkQwoWmYqq6urrmcJwQqlkSObGkwpGQlt2VHzUlm4DSIorjB2HntNIgrcZsWT9YjD7mnfLFWc2LGXt1VXehR8slcbqNXwYhXnnljQs+bA5kXPT9UR/VRbVL9TVfQd7+2StndvyyFLj986x+zopbpuXvwaqVz6fs9Z2x665ojmGCuwzrfWalPbOIWpgsZJacmXbeP2XlJJ//4vm6/T/0LUEsDBBQAAAAIAAAAnF27oMG5yAAA
#AFQBAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93XzNfVGFic19Jbl9BbHRfVGFiLnJlZ12PUUsCQRSFv+fA/yD7A0KCXoIeROwtAot8aEU0121QdmK1bP98+c0ISXG5MOfcc8898/M9JdCwInJgR58JFbXcjj0tnczYaRBFcZ9n563TIG7E11wysHpc5H7hjY2ajjkf6k7qUo+KNQu5rV4ljzxwxxNTht4cy9zr+ao6qo9qk+pvupKR+61Vye7/ZSl1+eJd/5gVrczQ3U+vNjpXvmc5Y+GtU45ggoUOm3ynVp/YxC1NFzJKTgW3bh+y84qb/ONzXf3+PvURUEsDBBQAAAAI
#AAAAnF1ghaDFyAAAAFQBAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93XzVfVGFic19Jbl9BbHRfVGFiLnJlZ12PQUsCURSFv3Xgf5D5AWGLNkELEdtFYJGLRkRznB7KvBgtmz9ffu8JSXG58M6555573s/3lEDDisiBHX0mVNRyO/a0dDJjp0EUxX2enbdOg7gRX3PJwOpxkfuFNzZqOuZ8qDupSz0q1izktnqVPPLAHU9MGXpzLHOv56vqqD6qTaq/6UpG7rdWJbv/l6XU5Yt3/WNWtDJDdz+92uhc+Z7ljIW3TjmCCRY6bPKdWn1iE7c0XcgoORXcun3Izitu8o/PdfX7
#+9RHUEsDBBQAAAAIAAAAnF14q7y8tQAAADwBAAAtAAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93X0RyaXZlX0xldHRlcnNfRmlyc3QucmVnVY/NCsJADITnLPgOpQ8gHvQiePLnpBcFPbgiYlu7KK1sq7Uvr35uQSkhkMxMJsn7tZVVpki5KhUKtFKsM1ihUk41yAzW0uX0gTbwDtbSZ/RD9dQnuur43CnVBU2tg+7oGrXBI1aiI9gVL6M18wlVBebgjJZ4nqhz9A1n1L7OaMK88/oMvn2L4dKnbvjnXuG09xeF7Eq9wxTM6gG3IEuimZ+DOv9xqDHbKu8QaeQ/+8fg9+U3P1BL
#AwQUAAAACAAAAJxdYyQQpbQAAAA8AQAALAAAAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd19Ecml2ZV9MZXR0ZXJzX0xhc3QucmVnVY/NCsJADITnLPgOpQ8gXrwInvw56UVBD66IaGsXpSvbau3Lq59bBEsIJDOTSfJ+bWSV6ySnSoUiLZXoDFaolFcNMoW1dI4+0hrew1r6nH6gnvpEV52QW2W6oKm11x1dozZ4JEp1ALviZbRiPqWqwDyc0QLPI7VD33BG7euMxsz7oM/h27cYLn3qhr8LCq9duChmVxYcJmBWD7g5WRLN/AzUh49jjdhWBYeThuGz//h9+c0PUEsDBBQAAAAI
#AAAAnF2UyhfptQAAADoBAAA5AAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93X0V4dGVuc2lvbnNfRm9yX0tub3duX0ZpbGVfVHlwZXMucmVnVY9NCsIwEIXfWvAOxQOIGzeCCxHFjRsFXRgRsa0WSyJptfby6tcUQQlDZt5fJu/XVpmsYjlVKhRppURnsEKlvGqQGWzG5JgjbeA9bMZsmYfqa8DpqhNqp4uuaGoddEfXqg0ZiVIdwXKyjNb4U7oKzMMZLck80Tv0LWf0v53RFL8Pegv/v4th06du5Lug8CATvA9esCQn9PuwY08LPM1Gc+6cu3GW4GPQKvhjjcK/fs/3j019AFBL
#AwQUAAAACAAAAJxd4k0eRq8AAAAwAQAAKAAAAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd19IaWRkZW5fRm9sZGVycy5yZWdVj08LAUEYxp+z8h02H0AcXJSDpFxcKA5Gkt1loxnNYuyXx89s0TZNvc+/d555v9YqZJXKKahUooUyHeFK3eRVwUxRC5ADJ1qhe9QCbMEDddXjtNWKd6OTzngq7XTHV7sNOzLl2sNd2GW0JJ8zBTiPZjRn54HZ4a81o2Y7owl5H/0WvdnF0PSpK/tddHiYMdkHL1g2Z8zb2LGjGZk0drKgEVOIqVTD+Jv/6f9+9r0fUEsDBBQAAAAIAAAAnF0VxR84
#tQAAADwBAAA1AAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93X05ldHdvcmtfRHJpdmVfTGV0dGVyc19GaXJzdC5yZWdVj80KwkAMhOcs+A6lDyB68CJ48uekFwU9uCJiW7sorWyrtS+vfm5BKSGQzEwmyfu1lVWmSLkqFQq0UqwzWKFSTjXIDNbS5fSBNvAO1tJn9EP11Ce66vjcKdUFTa2D7ugatcEjVqIj2BUvozXzCVUF5uCMlnieqHP0DWfUvs5owrzz+gy+fYvh0qdu+Ode4bT3F4XsSr3DFMzqAbcgS6KZn4M6/3GoMdsq7xBp5D/7x+D35Tc/UEsDBBQAAAAIAAAAnF2X
#cZwJFwEAANwCAAAkAAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93X1NlYXJjaF9Cb3gucmVnpZLRSsNAEEXvs+A/LH6AloIvgg9iUwUpAa32wUixyVaD0sAmtfbn1bNT0KYVVGSZbObO3Zk7O/v+NlKpmQpVWqiW06W8HsBqNQpagiRES7wK3+mGeCBa4s/wD7WvDmtXO2a3etQTnKXGmsNbsTNyeE11D/ZMrkxXStXXUCOdUDMBGZAzh13Br+BGVltdplPOB5YHbTa0ZOSZs6dYTuTO9OxRycMdUrtG2YQ9GBb3HLUTTr/CO8aCde+IFSync11Q85rcUfFK1cJOesO+07yt+ifd
#WUuP04Fe+G5rbPcwAIu3GvmNTS7RGbfeo36K17NI7KJrf1P6+/uUNnv+/5TW+1qf0W96jVMqqBLfYqEje3lfq/vZX7QPUEsDBBQAAAAIAAAAnF2mODpzFwEAANwCAAAlAAAAUmVnZmlsZXMvU3lzcHJlcC9TaG93X1NlYXJjaF9JY29uLnJlZ6WSQUvDQBCF31nwPyz+AG0PXgQPYlMFKQGt9mCk2GSrQWlgk1r759Vvp6BNK6jIMtnMm7czb3b2/W2kUjMVqrRQLadLeT2A1WoUtARJiJZ4Fb7TDfFAtMSf4R9qXx3WrnbMbvWoJzhLjTWHt2Jn5PCa6h7smVyZrpSqr6FG
#OqFmAjIgZw67gl/Bjay2ukynnA8sD9psaMnIM2dPsZzInenZo5KHO6R2jbIJezAs7jlqJ5x+hXeMBeveEStYTue6oOY1uaPilaqFnfSGfad5W/VPurOWHqcDvfDd1tjuYQAWbzXyG5tcojNuvUf9FK9nkdhF1/6m9Pf3KW32/P8prfe1PqPf9BqnVFAlvsVCR/byvlb3s79oH1BLAwQUAAAACAAAAJxdR0vRlhcBAADcAgAALwAAAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd19TZWFyY2hfSWNvbl9BbmRfTGFiZWwucmVnpZLRSsNAEEXvs+A/LH6AFoovgg9iUwUpAa32wUix
#yVaD0sAmtfbn1bNT0KYVVGSZbObO3Zk7O/v+NlKpmQpVWqiW06W8HsBqNQpagiRES7wK3+mGeCBa4s/wD7WvDmtXO2a3etQTnKXGmsNbsTNyeE11D/ZMrkxXStXXUCOdUDMBGZAzh13Br+BGVltdplPOB5YHbTa0ZOSZs6dYTuTO9OxRycMdUrtG2YQ9GBb3HLUTTr/CO8aCde+IFSync11Q85rcUfFK1cJOesO+07yt+ifdWUuP04Fe+G5rbPcwAIu3GvmNTS7RGbfeo36K17NI7KJrf1P6+/uUNnv+/5TW+1qf0W96jVMqqBLfYqEje3lfq/vZX7QPUEsDBBQAAAAIAAAA
#nF10YZ3W2wAAAAQCAAArAAAAUmVnZmlsZXMvU3lzcHJlcC9TdGFydF9BbGxBcHBzX0NhdGVnb3J5LnJlZ82QzUrDQBSFv7XgO5TuFTfdCC5EuqwUC7pwRIr9C8ZEkpTYl1e/uUVs36AMmZl7z7lnzsnP9xMFFQtqeloGPLBkba+lo2FnZyxaWNXWAx7FG9HCurIeccmV65yz+J7Z8C5nxytbeXt2UmPJirm9Uq3EzPmVt95eI5aYqPnmvZa/xxLH7hJ3zjfBr8SPvWTNLtQ6XsLLkFtfK90/Xa38wonel+rwM+TGs49kC64jx+E6hUxTzzJUsvfMH/NlmjJcZ+5f1ns7/39g
#EnrbyJp503Cxdp/zoU7OfhGTv1BLAwQUAAAACAAAAJxdqU2Ryd0AAAAEAgAAJwAAAFJlZ2ZpbGVzL1N5c3ByZXAvU3RhcnRfQWxsQXBwc19HcmlkLnJlZ82QzUrDQBSFv7XgO5TuFV24EVyIdFkpFurCESn2x2BMJEmJffnWb26R0jeQITNz7zn3zDnZ754pqFhQ09My4Ikla3stHQ1bOyPRwqq2HjATb0QL68r6hkuuXOecxffCB59ytryxkXdgJzWWrJjbK9VKTJ1feevtNWKJsZrv3mv5Byxx6i7x4HwT/Er81EvW7EKt4zW8DLn3tdL929XKL5zofakOP0PuPPtItuA2
#chzX9b/INPEsQyV7z/wRP6Ypw3Xm/mV9tHP8A+PQ20TWzJuEi7X7nC91cvaLmPwFUEsDBBQAAAAIAAAAnF3OOIXo3QAAAAQCAAAnAAAAUmVnZmlsZXMvU3lzcHJlcC9TdGFydF9BbGxBcHBzX0xpc3QucmVnzZDNSsNAFIW/teA7lO4VEdwILkS6rBQLdeGIFPtjMCaSpMS+fOs3t0jpG8iQmbn3nHvmnOx3zxRULKjpaRnwxJK1vZaOhq2dkWhhVVsPmIk3ooV1ZX3DJVeuc87ie+GDTzlb3tjIO7CTGktWzO2VaiWmzq+89fYascRYzXfvtfwDljh1l3hwvgl+JX7qJWt2
#odbxGl6G3Pta6f7tauUXTvS+VIefIXeefSRbcBs5juv6X2SaeJahkr1n/ogf05ThOnP/sj7aOf6BcehtImvmTcLF2n3Olzo5+0VM/gJQSwMEFAAAAAgAAACcXbk/+csdAQAAXgIAADIAAABSZWdmaWxlcy9TeXNwcmVwL1VuZG8vRW5hYmxlX0Rlc2t0b3BfU3BvdGxpZ2h0LnJlZ62RS0sDQRCE6yz4H4L3iEQjycGTEfTgAwU9OEE2m0lcsmTD7IQ1iH9d/aYTwb15kGEe3VXdXd3z9fmkQktNValRrY7u5TXHVysqaIPnArTAqrA7egQPoAX2EruvQx2x9rVn+1mvWsDZ
#6EVreFu2I4fXTBm+klxOD8TPeDX4ApjTHZ6SvDnbW8y1WQF/vWM7tfU6nRNTkXXKKymKxKZzbGoONLJeMk3geaquYEWrM0dptKjSsBxr29Ute2QaFtb3ijxn6v5Dj3/raA0j7Ppoz9vxG2/oKe03EuJ0CZYqtxVfUSdFpIw3IA1qoumITDoD8WT5mdK7evBzfjMHG2pAt6c64e7zSvcQf5ezx197XhMdcw9YGczclsf38WtW31BLAwQUAAAACAAAAJxdefhADuIAAAB6AQAANQAAAFJlZ2ZpbGVzL1N5c3ByZXAvVW5kby9TaG93X0Rlc2t0b3BfU3BvdGxpZ2h0X0ljb24u
#cmVnVZBBS8NAEIW/s+B/KN4rpVppD55U0IMiCnpwRWqaarAkZROJRfzr6rfbU1k2M/Pem7cz+ft9pKJmQUNPy4A7St7EWjoiG5EL2cqqsR7wIB9lK+vaesIhI88+e/k+8c6Hmg0vfKrbqoMeJUvmYiu9Avf2L816sSgXuNazMG/Ub7nA7nSBM/tj1tfyu7MEJ/1irX+TFVHkUi69fO5tnSttsebKd1JHcryR6Z2my3N03BprsRXPeZ8DvhmrL9y0kJsxZcgJx8aJWYoz8aHfsf+hNHvlyDj1zFUW+ZRiP7qdyifff1BLAwQUAAAACAAAAJxdvOzmE7EAAAAaAQAAJgAAAFJl
#Z2ZpbGVzL1VuZG8vQWxpZ25fVGFza2Jhcl9DZW50ZXIucmVnVY9BS8NAFIS/s+B/CLkrXnrsoRRBED3EpiKuSNpGCcpuSbXRP6/9soJQlmXfvHkzb/b3556OyIbEwI6CipZXezs+6Pm2cynbiZK4YCnfy3biKJ5wzoXnlJN8H7niWs0Dz8yp9atEtyzENXfWFcE38aLnQKNba+dGx7V10vuPCxxnC/p9OjHOR/njJEHnL7a855wjE5ip3bsh6txaP+WEpVkadW+s8vaZmpIpZ/9/GO8BUEsDBBQAAAAIAAAAnF13c20D+QAAAMQBAAAjAAAAUmVnZmlsZXMvVW5kby9BbGxv
#d19BdXRvX1JlYm9vdC5yZWddkEFLw1AQhOcs+B8evStePJUepCiK1ZRqDGJE0hrTQNonSUrxz6vfbnuo8nhkZyc7M29/vjPVWutdUVt1CpqpVEWvU69WX3QuYWtQBAc9wbewNXgNPtepzjjHOvI7pHehhmOKQYU2Prui6pla0GvRMP2CqnfXQh9UpTts9Ilj4di4rZbMNaDgvhW+JX8ET26eL7rWLTmf9aaJEo1JMKG+4zuGu9E9bK4HuCs9KqM/886UZI2nqt0tZ8ZQS7/jWqpcf3f0H6cHeXOUU716qgGuEbx7v+11zjeCMt/nkoyR11T+mgTFFLXddgca6WSvYooJHv1+
#54es3V9QSwMEFAAAAAgAAACcXcUsK5a6AAAAKAEAACQAAABSZWdmaWxlcy9VbmRvL0FsbG93X0VkZ2VfU3RhcnR1cC5yZWd1j0FrwkAUhL+z0P8gubd48ehBxdJioxJFKU0Rq6kEJZEkIv3z1c+l17I8dmfmzby3198VOQU7Si7UtEnI2MvVNFT8yIxUc1EpbrNUr1RzcSHu8kTH80Ar1AcvjPW8s+aNKUP63mti76HaKxPVlLnaMwtW8klgZiYezd1amRNSPXdUydfWtzukYZu9+meYFpnTsLGn4cyJgX1l2H3kdhu+TMx0RPR4/HMM5LccTLknn8PvY187O/9z3QBQSwME
#FAAAAAgAAACcXb5lcgDRAAAAcAEAACIAAABSZWdmaWxlcy9VbmRvL0Rpc2FibGVfRW5kX1Rhc2sucmVnXZDLagJBEEXPOpB/ED8gZONGcBFUCASzGF+IHYLRiQyRGfE15ueTnO4gxNDUdN26dW/V9PfXlIKSFRU1expk5Kyt7Tmw49NKX7YQVeIGE/mdbCEuxS3uuPfccpNiziNPama80mWsXyZ6ZiQeMzTPCN4V73rWLHTLrQx0XJpXev9ygevdgn5HO2J/KX+9SdD5zJZN2jMygQe1JyeUOufmwS0WKj54S3N7Vk9G1GyTZuj34Ilz13a+pH9q/tP101aXWpOOqE5zV7TT
#a/w9l5eJ8QNQSwMEFAAAAAgAAACcXVbQoVIvAQAAbgIAACsAAABSZWdmaWxlcy9VbmRvL0Rpc2FibGVfTGFzdF9BY3RpdmVfQ2xpY2sucmVnVZFLS8NQEIXPWvA/hK500eDGlbgoIgg+kPhCjKQxjTY0JJKkVf+8+t3Jq6Wk986ZmTNnzv37fVKmQguV+lItT4FSfYDValTpB+ScbEZUEnt6JF+RzYgL4mP5OuK3rz37TsDutTQGzzprxXpTTp9DGnIpZw7qZkw5E85MG/Ap95x7ohU1faad9N4p6BkaY1jBHYP7w/QD3do0l3V17j/d6puzUTFoinTVKYk021IS6WxQ4sPv
#XJmbisz6Rj0xbP3sVN/6tN3chFF7SbWHw0tDWy2tQ+vOfeeOr8PBxxdd6BKlz6bkgXcJiG7wNiK64x4o5HTMDcyxaQx1bZor8LrLhdp94xC+NRWuviC/+6IhzO0OpVVUIDN6N7ZTArLQqymcDM5t+za6NtEp79nv475/UEsDBBQAAAAIAAAAnF2/K6XsgAEAALYGAAAiAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfQUlfUmVjYWxsLnJlZ+2VyU7CUBSG/7WJ70DYa9y40bhoikajDAGUGGtIGSVWaloGeXn1u8eCYNBodMHCNA09w/3P+e7Ey3NDAw3VUaypUuVUVVd9fKlG
#SjTDc0x0gBVj53RFPCE6wB5i72tXezzb2rL3Rqc6Z8y1mrpQWb48fpsq8usTO1OJaKAasRPV1cBfNU8RzTbaMeqxelQMVOErMv+MeEjFkO5cBwFddckKNSbD5a6SeFQKVDCSUC1yuuYrYI14PdOK0E0t59a6z2ti3jHZeR2hNjXujg6McvlZR+zrEhrHU4KtiVXju2q8b0xT9BPUl9kG2OknM7BKtY5y3vn3WR3Zzh+s2D/BRwIPtcj87hy1reeISsMF1QPvENVNJaiz9xNiZUb2qBdyIlxun29H8Uj+HeNGX67C5pwDP9O+p4+YWLyxM/+zvg+zuzrNbuZuZs/3XM7OTcr4
#ls10jpVzlX+zUt/h823/JNkuX/23CFB+oo8o69jd4h5jJ3azt/F0FrOxzFKxGu/8r1BLAwQUAAAACAAAAJxdMBuhbbUAAAAWAQAALgAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0FJX1NlcnZpY2VfQXV0b19TdGFydC5yZWdFj91qwkAQhb9rwXcQH6CI4E3BixAqLdYKRiqlSmijlIAksFFDX772y14ow+zMOWd2fq5/G0oq9tS0NAxYceBHruFE4FfmSbUU1eIB7+pBtRRX4gkPjLQ+veifPDP3zwc5ryxJSYw5C2Oq9sKb6pbMioy1+UKUcrZrsHflpDT27ubXHK06mG9j
#DFycXJg1Mhu5xI4zvvhW65TMioJd3GUoOqkF3yFT72jjFXse4853G9/27/wfUEsDBBQAAAAIAAAAnF20JTbrrAAAABYBAAAjAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfQW5pbWF0aW9ucy5yZWdVjlsLAVEUhb9n5T9M8ywNJZfyhFKiadySkcTBRDOaUfjzWOeUB532Za21197n816SkHIg40GBR4ThJK7gTs5LzEBqIpQJeyyk51IT4VS4QZVAr0zJxZohI3lWbOkx175IaMJMeM5UfUQsxbrthYyrtoTshI36mL5qwcVdvLFxW315C3c5VBiOrjfy7N30WH7r8elyFvOk
#Q1u1Qs3lgKZyS9UydccEf/n3fxtfUEsDBBQAAAAIAAAAnF0wRIMB2wAAAAgCAAAoAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfQmFja2dyb3VuZF9BcHBzLnJlZ82QzUrDUBCFv7XgOxT3ihuXLlqVFkQX6Y+IEYlprcGQK72W4sur370FteADyBAyZ87MyTn5/LihoWNOYEOkR8GCpbPIGyvenVzINqIg7jGTX8k24k58whHH1j57+bljxKU3tzxwxlS9QnTNRDxlbF9Q+g48qbmhUm3h5ErF2j6oveVKdr2V6q3dSPud/K6TkoFaNS+6TyrrfNl3UrsXrT6vVpu/U3m/vYvc
#Z98HDOUCj3KtTmNWP89/onLaiudunXL4D7KOxUmt5vnb/9/5U+bfySZ2Syvl+UnzBVBLAwQUAAAACAAAAJxdpwEF5hcBAACGAgAALwAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0JpbmdfQ29ydGFuYV9Jbl9TZWFyY2gucmVnnZJPS8NAEMXfWfA7BO9KL14UD2msVPxTSa1FjJTaxhgIiWQjqV9e/XVIIBEEKctmd97MezvzyPfXXKlyrVWolpOnULESMKdKpT5BRmRTooLY0wP5kmxKnBMf60gD1r72bJ8aI9dSL8qo9TS0FxJuqTEc6BKNld6M8aSxruA8aqFAMzoIiW51
#TzzTlHuoiLPQK13Uxo1B7kAyNFfsGNVINxaV4K6pjtSfL0Jto3d4hamUerYeDnRuM7ddTzs9DqndgHwwQ2IvVc30Dt4Z2rWprXViTnTX364ExqlAtuh/vLnWBJbPuWBSn/tYl/g0MncmusCxOXhoyG7u/P4buj60TvnoZlbRn2HrxWFT088EjVsx36pT1+4fUEsDBBQAAAAIAAAAnF1NP1DgrQAAABYBAAAyAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfQml0bG9ja2VyX0F1dG9fRW5jcnlwdGlvbi5yZWddj08PwUAQxX9nie/Q9E5cHB1YEqJFVIio9EAjG9JK6098ebwu
#cZDNZObNm33z5vVcYcnYk3OnxGNOykG9kgsFD3UGYq1QLuyxFF+ItcKZcJsmLb06NRcbhoz1Z01CwBRDVzkhVDbiRkzExkSaiFioDoUMV6kW0s60yTjtan/OSVOp6vivG9NzrgKhHUfnausc+Myc0u2r1ne11VSqbZlydddZzOcGnw6Nn/8q3lBLAwQUAAAACAAAAJxdmX9+wvgAAAB4AgAAJAAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0JyYXZlX0Jsb2F0LnJlZ42RQWvCUBCE51zofwi9V3rxVHrQNFDRpqWKIkYkbaINTbVoqPjnq99bLQaFNoRl3+7Mzs7L2/4MlGmu
#RAuttZKnF6Wa0Vup0FIbOgFoRrWg9tQHX4Jm1HPqumq64bvUhcXtQeMT/JvsMfluuclcfOi5835jaqpfVDmab0RqPhxSkF/Nw705iqly+pOSljvnTMewa3Sde+djpAe18T6E0dGTfDXIEz2SfbCWQtBIXWanzK5RcNORnk+8RKVt5+wjNra9V6VOH63wxHsC407XZ9wBOTdGUXGiwR18/q27ecBb/Md3r7L3naBebUfPXH1UZIe24S/t39gBUEsDBBQAAAAIAAAAnF2GmBGv6gAAAFQCAAAlAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfQ2hhdF9UYXNrYmFyLnJlZ8WRQUoD
#QRBF31rwDiEHkGThRnERRAhIRCZGEVskOpMwGGYkEx29vPq6RYJB4lKKpqvqV/1f1f3xfkVJRU5NS0OHjIK5uYYVS97MnIiWRrVxh0vxpWhpXBnvs0dP22UnnUNzm5x9LWI3DDmV75o7jpmolRmdcWE8YayfEbxrZuq1TFUqzIzke9CvZfvCwoZGkO/Zilhfif+cMsj8yhOLtENEAgN7X1SoZC70b9OEXWeZ2vfIfVIfiXc5Em9Tb85B2nZt/T827/3z5ufei8RSijS/vMX35kMrcjNjGQcqF9rKGaPO9jdY/348n1BLAwQUAAAACAAAAJxdM0lllG4BAABEBAAAKwAAAFJl
#Z2ZpbGVzL1VuZG8vRW5hYmxlX0Nocm9tZV9BSV9GZWF0dXJlcy5yZWedk0FPwkAQhd/ZxP9AuGu8ePRAqggRlYCBGDEEYaWNLUvaquHPq1+nSDgt0WzaZmbem5k3O/3+GivRSgt5fapQQwM5LfEVKpVrg+eKaILlsRsaEc+JJtgr7HOd6oxzrCN7ntTRDZxHTdXTvSK1+E51yzci1tUd0YmGxNp60Bj/wDx9MqbknfM4Kkx0jcfTTYo9gR1T2SvDerZaTbhdMns6dGR0dFmaniX8pi50ssO9m4JXoimnTyZnuubGqLSE+Pu1h+RacpzNqOYWB9hVtRlRh+KYd2bsEOeS2Ado
#b1MpmIUD1QIbYrW3t9myd3urdmz3F1uOzBDhLP/DrVGY6+0gY2W31kPXHEZKl56JVv3OdvOs/L/3mgYzdgyxBu3QmZvS8C50ttvtbb+HdjM5vcRB1j4ush5L01ISiS1Ss8I5MkOW3OtML39g1vjINrCec1hjtWUJqAWbXlfc2O5EVrEMckdUqf6Lalc3VDvU3Q9QSwMEFAAAAAgAAACcXRgpn8vqAQAA0gYAACAAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9Db3BpbG90LnJlZ82UW0/bQBCFz3Ol/geLF14KoqXc1QfiBlGVS2RuQriqgpMUC+NU2CEgxF8Hvh0nwsZR1Sp9
#QJa9O3Pmesa7T48nipWqo76GyuQpUFe/0GXKda07NE3QGKmP7OkY/Bo0Rk6RlzSvBZ73emfvhnmkautcCbaefCx/Y5+w5sjnGrDmI//im2Of6RKsTXQX50zb+k6kU/0kwhF1BUh7OkQ+0gH7QCFrXz28h+bXRbNLpoh9n3gFFqraY0i8ARbOPgWvdhQS+ZZ6E+vXIaE28b0hQ0rkLvsfVuEM2S8sZrXDRqm/GX3BfmixOlo3pl6ej//AWma13Fh3Du+N5hFVevGQCstpOGyhSSxTjJz9JatVuVr/mLFDqzbVPjF6f/RwzM39B37aWCQlXrIaMztU4zPjHfa7rD7YN1hqGjf7
#2qLqE/SBad4mN4HVko/+2To71fPlGZbqwwQkwuMK3P3t4zPetkrqUVMq7nBbdCew+lbPbLWHlk22ZbleWHWzKLPi1zgp206+BfZK3NTnNfbxNEt+l+k1u7No4tHdeGEzjSxzzv7W2L8yLgZT/s/Tc39g9RWnrGm1Obsx7vwb1lNEl+VJ3BO3oUXe4jZchKNV1lWeOX0m1ldep1vRstZs5+yXwDbZfaKTLXS+HkoMPwNQSwMEFAAAAAgAAACcXcKi65f9AAAAkgIAABwAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9EVlIucmVnpZDdSsNAEIW/a8F3KD6A6IU3ghcl1h9sVaK1
#FCNSTSyBmpSmpfTl1S8rKhGFigzJ7MyZOXvOvr4MyClIKVlS0SImY2yvYs6MlZ2OaG5VWre4EZ+J5taF9R7b7BibbITvlhPO3BlyT0RfvtjqnGvrPleeYxLzKtyQ8Wx1zMicOV9zPsk9duL9xoy7wLv1OXWohli2jrMjHpjYS8UP/C/DTsp+0PQVu3/Wd8GRvQHtgCf0VPUod6nuUo1ze823S+RbOFFrLsSbL5V80//hqs3UiMSm7izC9v+dddUfyd313DNHYqe67Pzo7VLuSfCXe2O1ptvf/EyMeqaJr+viDVBLAwQUAAAACAAAAJxdAjRj++QAAACSAQAAMwAAAFJlZ2Zp
#bGVzL1VuZG8vRW5hYmxlX0RlZmVuZGVyX1NhbXBsZV9TdWJtaXNzaW9uLnJlZ12QS0vDQBSFv7XgfwjuFTeuxIVURfFJFYsYKdamNtCmJTNV/PPql0ulIGFy7znnPs7Mz/eAmoYxCz5JFPSpeJdLZFq+ZE5Va9FCXPCo3qrW4kZ8wB77fttsxTlcz0jrjkqcmUYc+5/wyoqZXBFZVzU3y058k0vmc5ZWVIFWjMSdn83OkdrUuo9g2tj7zDmXen1iyBW39Dg2Drk29tQuuFEtuVc744GBfD+YO2fMYnsdvkt7OtTKJ89EbyX/3+kk7lIF171IN3npezWizEt42pH785/NNzdL
#eurukmJCtvKI3ej5BVBLAwQUAAAACAAAAJxdncEBogABAADuAQAALgAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0RlbGl2ZXJ5X09wdGltaXphdGlvbi5yZWd1kUFLw0AQhd9Z8D+EnvRQaYVeFE9tQZBiqaiIEWmbtQ20uyVJDfrj1W8nogSRZTI7783OvMx8ftwrl1emoFqlEs3ktAIrVanQG8gYNicKxInu4AvYnNgTD3SiHudQB2bn9sJrroU25CbkrokK67Mibnp52ACekZOB7rXDz+njTEdtPdfcgnln3acaGnukEciGnFdjos5rKlQgW+zdKjUaj03Xoy51hbIHPetW
#N9xmfFOsqz42wE75j4gEvfC6NtUOZEKlJfdA74ZL1Z5biq49GTHfw7enlP5R+5/W2N0RVd/TKvVk6jtUaE9tgo+z6+gCX9t2Mp3ZLn5P/2cv0b4AUEsDBBQAAAAIAAAAnF3CPmRxHgEAAFoCAAAqAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfRGVza3RvcF9TcG90bGlnaHQucmVnpZFPS8NAEMXfWfA7FO+VUq20B0+poIhVorWIWySNaw2GpiQpUcSvrv52rGA9CbLszv83b2Y/3ifKtNC9CjWq1FIsrzm+SrVKveA5IpphFdgtXRMviWbYC+yedtXhbGvL7q2OdUrNje4U
#aQxejDXSFfZYl+ixHLLQA5iNEtA8ngs8Oagp14PvdGZWib9aZzttsnV0yNFXeCLjU1Mb3qlx2dHQJkk0I8/TdUlWbX3mekSLrGuIpVhfM51zh8bhyaZegnOo9r8n/Ns8KzLK9RSbu3YgP8Mmt58IEQeTjGr/i+8JfUJFQBwRaWBTG4+aPSdEPCjfO3pVl/yUn0yJDdRn1gPtI3toQQ7wt3m7/LNHm2kP2eckZKZ2PL63H5v6BFBLAwQUAAAACAAAAJxdKxRPKcABAACoBAAAMQAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0RldmljZV9BdXRvX0FwcF9Eb3dubG9hZC5yZWel
#lE9v00AUxOdcKd/B6qk9tOLCCXEA06oVNUSlIqpIhZzYaS3yB3mdhnx54OdxqmCnCKpqFe2+efPeTuZt8uvnQIXmyrTQSkGRLpXrFiyoUqk1yAnZgmhBHOkz+ZJsQTwnfqljvWDtsV4Rv9GUVXeLlGrpuhmniooxWHPT3JyUKGKfmPudNTWrYdf9gzOBtQAvnMldtbKmO04zkMq9Uu97+qIzvUf3tb7qQh8Vo+qCc8IekzvXB7JDfSJ3qisNwC+N9Lmn0VDQNYAkjkrwYKUVWNuzod7BvTcvR0/S0XODon06l2blVFatii7/1LfN0FjjK/v+jQ6vdaQevXqPOJ21FIxBj6wx
#uGPNa6YW6WCjIdvMM/iWJd4/zCDokHM9twjG0lPO2Et3vHVUn+/dM+rcs51d71mT+B/fY6sqN562X2Z3Kuc7btxY4T68+rWnGhmPqd7lhn/436cu8jufo2nCPrar5cajh++wIlNaT+PvyOfupLJHfztNdu2qtTvcuXpCtoS37X2AU329xc/DJ07hms8V52TH3diuVp7IFFbuibTRofHwx79DYkdSXs3fHR/w5kb0ONEPorG/d1O/9fw3UEsDBBQAAAAIAAAAnF1HZtMrDAEAAAIDAAAnAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfRHJpdmVyX1VwZGF0ZXMucmVnvZLNS8NA
#EMXfWfB/KL0r9eBF8CDRYvGj2lqLdEsJzTYGSiNJ/Mg/r/4ci016KApFls1k5s2+mbc7H+9DJVooUqpX5WqoJ6+YWK5CmUoiZ6AJXorf0D14BprgL/APta8Wa1c7tkc61wVnHjTRpboKdIKd6AobgHV0DerUB2vrTkPiPYvcwDiHd8r2VHCc+fIy4jl7Rg9O9X7X/YGe+A/J9BpbP02432CZ6xnEkz/QKZyJXpZKOpy/BQ2teoHmKktTx9rbgrrfaAnoImN5osXaTbta132+IXaqR+OIf9RWkS42svzAOGbkxqYoomJq6JG93mod/IvW6g27mreagrI2EyV1ij++7Gal3zP7
#CVBLAwQUAAAACAAAAJxdT2nHvnIBAAC8AwAAKQAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0VkZ2VfQUlfRmVhdHVyZXMucmVnlZNRT8JQDIXPs4n/gfCuMTH65sNAFCIgASIxYoiMCSRzM9sM+ufV75YtAWQaQy53PW1PT9vt63OkpSLNFGulVBX1FWgOlipTog+QBt4lVoxd0R3+BO8SO8I+07FO+B3qwM6Dmroh514TtXWrujzuiTrcdXwtdfGONcB3paFG4H1DejCG8PqcgApjcpyVgKecZzSMTc0c/6NVq8IZ65W4kDvDuoSnpyeLqZvGjKd3/qu60NHerL/jm3rTFBUD
#cmb4p2QkaIm4p7AEoJvxP5Wf6pxZ7apdkJ8xE98ql/MVXTdMX0LUfzsoGJr5bmPbrkftAajrxkdNuQLH/EJF11FAVmS7inJN+3OuQSKr0SbPJypk5zGzdG+c63z9Fjm8w5ObbGh6MvNFKE63GLv4Vrw1rl7Rcy2PLKZZrqdGZTexzPQ7XR4sLWqU57iodR9D+ANmEPwaPzAVielK8q9qrW978iP7phY7e9zchQcWGsN2jeJ8A1BLAwQUAAAACAAAAJxd5wtm5eQBAABKBQAAMQAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0VkZ2VfQWRzX0FuZF9TdWdnZXN0aW9ucy5yZWed
#lE9v01AQxOeMxHeIOEPFhRPi4JZGQVBaxYWooqhy/mI12JbtEvjywO+N7ahN6gghy3be7M6+2dnn/Pk9UapMc+XaqNJAYy20AqtUq9QvkFOiKauc9UCfiZdEU9YZ61c60kuup3ri+7UZmRJNtSZ3oDNyZ3ByWLmWVGpqrhwtec7Av3MtrCQho6le6TkZS/AF+JTITLcgBdFCd9xNxplifeSdkdd00XFCtHJ+5t1LowOUha5vW36lb65YGF2BJGBV60ICVjsvsb4BSptKR+74i0Z6T0dXutEHnetEEe8bVEX8Hukd2k51jcZzDXWpCfjYyAV11nYnpVoFsu/V9darr97tGdVC
#l5d2+IJniJ24w9oO1g/8n8N4oxcHuCP2nPN+y70Eu4NXkxMciT35oO1+lU5RvONbtOdav5JGQ+zT9MNdh1368yOrCtmZT8iC3NJOldtODvE/EQ3s4c5pCnXXPv27jKa7jb+I/hPav+MEfG28xtu81d3w+lndNIa8Szs5ZiKB8ROfQwepVQS/HlO7f4LGnnkCNt+Z48OJH5u1aX2KrbtuJ9uv999rVJzSBA8LninrQy7E/mZrfx0rOqsf7b9iemEe/zuhzrOodWxqXkwvU3gz71VsKx2D1/4fzO5V6e6/UEsDBBQAAAAIAAAAnF30LxfYowAAAC4BAAAyAAAAUmVnZmlsZXMv
#VW5kby9FbmFibGVfRW5oYW5jZV9Qb2ludGVyX1ByZWNpc2lvbi5yZWeNjl0LAUEYhZ9r5T9s+wO0FHeupJRI+0GyktrJTmlXuyR/HmcnJFeazvSej/fMPO4rLAUZJVdqPEIMB2k1ZypuUsZyrVgp7rGUX8m14oV4nw6BTpuWw4YJU+2s2TEiUV8oNicWT4g0h6Rymu3mhZKjWhbsxY3mlJm0i14wbF2j/6VEnHQb/chnKHSF30xMrl6jOXftmUs16cFf6d6nO3jl33gCUEsDBBQAAAAIAAAAnF0U5nS1xAAAAFABAAAsAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfRXhwbG9y
#ZXJfUHJlbG9hZGluZy5yZWddj8FqwkAURc9a6D+IH1Dqwo3gQkqLIEqJWimdUkoTNRCSosbYn9cep4tiGYZ59907Z96cT0tySlIqGna0SchY29uxZ8u3nQfdXFWp2zzrb3Vzdanuccud64ZW3K+MGHvnhXfuWchLVFPm6gUz64TgWbGS2fAhLbMzkfhpXcn+9QLXswV5tYlLvtS/niRIPvJFEee8OIGhdw++UErOrN/ihB1f35iqzaY8xXRhqo65DY8SC3v/eR0G5puoU/rx13+rG9k/UEsDBBQAAAAIAAAAnF1Da4q8uwAAADoBAAAlAAAAUmVnZmlsZXMvVW5kby9FbmFi
#bGVfRmFzdF9TdGFydHVwLnJlZ12PQQuCUBCEv3PQfxB/QNShS9AhJCjKiowiMkRRQggFLaQ/X417qIjHe7uzs2925/U8kFOQUtJQ47Al46JazY2KhypTsblQKeywF1+JzYUL4SE9+jpdOnZPzFjoz5GIJWs8JooRvqInbs5KbEigjoCdcl/I4y7VStqFJnmm3c4vuaorUx7+VUOr1z+b+MSKsbZvNwzZmKc2P9tmrqbnJFZJxJXSmtqPRHqZXLqM9TbmNGVkvr5n8PHY3jdQSwMEFAAAAAgAAACcXWVmF5zBAAAAYAEAACcAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9GaW5k
#X015X0RldmljZS5yZWd1kEsLwjAQhL+z4H8ovStePImHopaKT1QUsVLEqhSKQusD/7w6CaWIIGFJZmZ3dsj7tSLhTMyFBzkOMw6cxOVcyXiK6UlNhC7CDkvpmdRE+CzcpE5Dp0rFVqvwyIuJg7Bf7HAYWceu2Lu4vVVNn8NvjljakR03UnUY5w0BA6VZEzFkQgdPdyRPT++APmOpIXNpPgs5ekpimKlcU7svsclCzRiUic9VR20Iy5Qm43fCrd3uyi3VMfn+dbq0qZU/YeoDUEsDBBQAAAAIAAAAnF1qAuJRVgEAABgEAAAtAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfR2Ft
#ZV9CYXJfSW50ZWdyYXRpb24ucmVnzZJbSwJRFIXXc9B/GObdqIdeiqALXSDTGFMJj+S1FNQRT2b9+eo725pMJMqnOOyZs/Zl7cvZb69V9TVSR6lm8oqUqKsHdF6PmugFzSnWPigFR6pgn2Dtg0fgXW1pm7OpDZN9ixipqZYG+EbcBpzAH8GXamo8bYsPOVKzd00bskTIGBzYz4keGssxt4llqOlCl+S41Z1OVKbiBFTQDbisEvdEjn9RZ+iqOjK70xU1ty2fR+7J5TL+OXvd+GNYPLoC8ky1Hp7Q+3ffxR47xBzwnZlfR3s2ka+z88N0GnB65Zj5nL1l7A0sY5vDFPEr+s7T
#V8m6LYETui3SrVvJNu/rkBpjm1eeClf5xVn/wSfStU0rvEnbXik2hk+vArrix0tVbUN65pHLuq1xX7dmh64HCrvhso1wVsmQ07StrS/kWjeTt917su3ogn47reW4/zS95dr+Os13UEsDBBQAAAAIAAAAnF2LR35NhwEAAKoHAAA0AAAAUmVnZmlsZXMvVW5kby9FbmFibGVfR2l2ZV9hY2Nlc3NfdG9fY29udGV4dF9tZW51LnJlZ+WV3UsCQRTFz3PQ/yA+BkbS90NQ2UaSZviRRBuymatLorG7VhL969VvLhoZEQT1kHEZZs69M2fPubO6L89NRRroWkPdK1FGVXXUJZco
#VawxGY9qBBqCMzqjHlONwAPwupa1QixqwcaFjnTMmXO1VFBJe6oRHqMFd4Woy9cSI1EPrj7R0QO4YIypoVRl5oFGsAWmrz95rg9Tj1xsuru6tKfuakdZPSrUlvLs3EZRnpHTBijQGqs80QblwJvsDFk55QHh5lWqASdDzjzB9j1HB+iJYW9POjUmtw9fWzeojMmNzMd/8D1vDp2iO/jnzVkJPVeoCuzeDvHSR7XT7JOf/3e3gTan8Ks+/E3HDVxWQSf4bIGc96qpquCvriYdcXUfBxGM7o4TRognX7PfBOd5xI7YvKYfvgC+Tq1fjiWi4vZ79OaW3NDOxBP3WdQMVeSMqwXm
#crZLWfqT+9RRCd0FNJdYl5kL1Irweb/kqfZ26xlzk9q+aT2x/3bnz/1COrBOHf7s3b7vxitQSwMEFAAAAAgAAACcXQznBFfxAAAAVgIAADsAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9JbmNsdWRlX2luX2xpYnJhcnlfaW5fY29udGV4dF9tZW51LnJlZ92QwUrDUBBFz1rwH4r7ilGruBCUEFFMLdTSIkZKrFEDIYUmYkX8dfXk0aVfIMPkzZ375r65+fmeUVLzxJJ3GnqMKXix19Cy4sNOIluKluIeU/mVbCmuxQN22TO22Qp5zyXXztwxJyblnFsjMedqj4wJGRdOV+p2
#Wpncq1VlJKzFcdBu7a39Dj1r3tTNw6bVZoNM9ZJH63yzaercQtRutnsIG51xyg6fHDibm0feGXj22ScSHVsdhrnC6sSIxH2eQ11YR7KRtxf2cr5U+8ttqrdYv6n10DOWu+JGtnM40vOEmf1x6MT6yHXR+ELzj/5Il79QSwMEFAAAAAgAAACcXfQi+i7QAAAAlAEAACMAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9MaWdodF9Nb2RlLnJlZ52QUUtCQRCFv+eg/yD+gKgHX4QeIgrBTLlmEq6IaNmFulfuGlI/vvruppSvMQy755yZM7P79Tkmp2BJyZZIg4xHVnKRDRXvMleq
#uagUN7hXr1RzcSFuccKpccxRygkduvY8MOOSkX6Z6JY78Yih94zg2edabsxF0gM9HRc6l3qXPDkvcLhb0O/NisoNCvXDTYJuzzKvZl072Km1NufFqg+Zadqx6dS1Ed0oyt6oruze/PFocu7kbXr1knZ642+c7XyG/lD9U3XPj1f8t9s+vwFQSwMEFAAAAAgAAACcXV/BAYesAAAAHgEAACoAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9Mb2NhdGlvbl9TZXJ2aWNlcy5yZWdlj08LglAQxH/noO8g3osuHTuIFUV/0UiiJ2JlIYSCBtGXr8YXBBGPZZmZN7uzr2dETsGJkjs1
#DgEZF3E1NyoeYkZSc6FS2GErvZKaCxfCfbr09Nq0bO2ZMJNnR8KcFT6eesJC3Zc2ZSnVEEobsyESH1hmrYlXzT2qMm0w8jSoEl+rzspg+M1rNLvUn1TaJ5Fn1VATCutqssY2mcvQ3pVy0J7sz+kyoPO9o6k3UEsDBBQAAAAIAAAAnF0GrrEKqAAAAA4BAAAkAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfTG9ja19TY3JlZW4ucmVnVY5fCwFRFMTnWfkOm3fy4tGDNiJ/W7LJahOXNtpbu1viw+N3LymdTqeZaebM6xkrU66jrG4qFSiS0RmuVKVCd5g+agay4EBr9AI1A+fg
#jlpqM3XV/G411BjPRqkmmitUj5tqyg3RRpqhJlqiDbRSDB95ZkHildwDa/iQ4HGogC/ZEx0S/fd1rk8f12bv/Q9u9e23850a/LS0sKRd+OwyDZOjdNX8dX8DUEsDBBQAAAAIAAAAnF2tOvAzJQEAAGwCAAAoAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfTG9ja3NjcmVlbl9UaXBzLnJlZ52SW0vDQBCFz7Pgfwh9VlFEFMUnFQVvkNqKGJE0TUOwbSTZWPLn1W8n8ZZHWTYzZ+Zk5swkH+/3yrXUVIVWqhQoVKqMWCWnUg2RM7I5qAAHGpMvyebgJXhPW9rmrGvN7hGxczgO
#O1NtnJliJUQqbYAc775ar9g6B1pY7dSYJf4Cr6/ri3tiXGc4BrcqGmxt+uZ4iV7wKqyvmsLwyh51oUumedAzVUZMGoJudAceaYgfKsIWqHB0je3tSNcoSUxX1eWinrqIer57ab1cb0eRafbxNnuKnZN7M1ZD/XaWzPCTaR2go9akmyHHS+n2t86mdjkHdvdR72tMqOyZAx3zXNmupjq0L/RzdroeIXm/SWfTZLrqdjf8tbnbTuccXvOPLsH3n/EJUEsDBBQAAAAIAAAAnF2TjtqI1AAAAHwBAAAyAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfTW9kZXJuX1N0YW5kYnlfTmV0
#d29ya2luZy5yZWeNkE1LAlEUhp914H+Q9iNTqDmLFmJFUlmoKKEhVqMMhMKMoP5565nrxnZyOefe933P5/09jMlY8c2aLQVV+qQs5Qo25Oxl7lUz0VpcZaSeq2bilbhBjdhT4SLYhEeezHlnxjOvdGh7z3jx7qh16alOGag9MGQs3w/MmxV/rPulpXaYmlOiXL7QFs5wjNqGGU7fA/3GU+6yDLkLrpytwQ1NtRYRif5THFFXa8lH4kRU95UyN2cu2wxMzLV7J3yErS7D9P+7dMO/pexUb61wjLs7K660P1BLAwQUAAAACAAAAJxd36tEGZ8AAAD2AAAALAAAAFJlZ2ZpbGVz
#L1VuZG8vRW5hYmxlX05vdGVwYWRfQUlfRmVhdHVyZXMucmVnVY7BCoJQFETPOugfxH3RpmWLsCKpLCySSBGrRwihoUb089X4FkE8LpeZw5s7n3dETsGFkic1DiGGq7yahoqXnKloLlVKO+zFK9FcupAe0meg16Vj58ichf4cSFmyxmOsnbLS9sR8AtGYrdiMHZH80DobJd6Ue9YYXYj57xZoNyJ3MnmJveYysV0zTvprlOUr1Ug3PNSzzXEZ0fv1a+cLUEsDBBQAAAAIAAAAnF245UA8ugAAADIBAAAmAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfTm90aWZpY2F0aW9ucy5y
#ZWdVj8FqwlAQRc+64D9IP6DYRTdCVyIUxFJSUxFTSjRRAyUPjBL689WT50LCI8nce+edzFz+l1TUFARaGoYklOz1Gk4c+dOZmlaqoB7yZX40rdS1+oUnRp4BD/FZ88bMOyt+mJDKS1TvLNQpn9YJmd/ATmZLLq3UmUvcWgfZtyyjP1sm72xH11+b9yfJ+DBtOPivYFrJ6Ih5rLuOhu844aOzBP1uw6l+zoZfWYXJq+82blowjnvdz3O8fQVQSwMEFAAAAAgAAACcXRACNzHpAAAA/gEAACoAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9QYWludF9BSV9GZWF0dXJlcy5yZWed
#kcFKA0EQRN9Z8B9C7ooXjx40Jho0KlEM4kqIcQ2DyS7sJoo/r75tEQmYiwxDT1d1V/XMfH6MSBQ8UfJGTYshOTOxmiUV7yJd2WRWmre4la9kk3lhvs8ue65ttmLfc8qZPXeMOeeSDofGMQNjR67PhWzGtVyPG0biw0AGak7VLlUvedYxY326TIWVFZUzFPLrs2RcGeehkmTqQCahsOQhpmtzHHeb8Ghlrl4ZnrnI9w3bHLDzZ+1JuDaOTW3i1XPPOHdt7uqz8DwLr//7dCOrPW3ua35uoXZTfyQ65UXf5j1X8Ya/nT/7C1BLAwQUAAAACAAAAJxd+t9KB/AAAADCAQAALAAA
#AFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1Bob25lX0xpbmtfSW5fU3RhcnQucmVnbZDvSgJBFMXP58B3WHoAUSJYlD6FoEghmka0sbjuWks5E7va0strv71JrhDDzHDOuffcP4f9o3I5pfKqVCrQVJle4UptVegbZoCagzw40AK9QM3BDnyttjqcli7s9i3DaalEH8QGmunN3ANt+BMyf/mU9wu0MpSb24w6S/y35vWsoca4PSnWreb0NgXd6wE8J3YAjvi91mRUlpnB3JlrAV8etUjnc0b47Yio4x36+VRRo4860tP5J9gd9fLfGm369OY6sYkdnrFC6mV6Z5OJrqgf8ifGvdiM
#lxrh0NxYCnfDW9nGU/Vsv6fT/dt1fX8AUEsDBBQAAAAIAAAAnF3/Plir4AAAAIQBAAApAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfU2V0dGluZ3NfMzY1X0Fkcy5yZWdVkNFKw0AQRc+z4D+EviuC6Iv4UKKi2FppxCJGpNZaAmkKSUT8efXsiEJZZnfvnbl3d+b7a0ZFwysbPujImLJkJdfR0/Ipc262Em3EGffmW7OVuBEfsc+Ba5ediJNQNMx5obY2Y0zhfsixtRlD3dI7VagLK3pXQqvgL/VdyyavR9G1bg88M2JCrnrkfeyZm7vixmypy4QL7pjJT4O51aXWdWEs9S3V
#JNTKd8abb5Zs917qWXt/l8mju15t2p/iNwPOYi5/nf3WdNavYyZD/RehT5rCmIfDtteAU/b+p5XiB1BLAwQUAAAACAAAAJxdxd3fhbwAAAA2AQAAJgAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1NldHRpbmdzX0hvbWUucmVnVY/LakJBEETPWvAfxH3EjUsXIoaIT4woITeIj6sMyB25GhJ/XnOcRUCGpqmq7uqa+21JoGBH5IczNWbkHOTOXCi5yvRUgyiKayzUS9UgLsQtGjR9VSqpPnlj4M4HK4ZM6NKxrxjZu2p9xqoZ72qvzFnKzxIz0nOrd9Q9svdixnO6TIdvJ0oz
#FOrPWTKm9mNyCSqP+R6/nORi2in5ShnrXs/dvyT3g5NT1vZcx5D8NtYx/frqdJuX//896g9QSwMEFAAAAAgAAACcXRU040rIAAAANAEAAC4AAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9TaGFyZV9pbl9jb250ZXh0X21lbnUucmVnNY9dSwJRFEXXc+B/kB6DCfvw60EwRAgqApNENERtRgdkBmYmKqK/bi4vxmEzs86+d99z/vYTUjLeyfmkpM6ImI29koqCbztD3VTK5Tqv+oVuKmdyk0saVo2zoBn3PHhnyoIBj9zxYg3Vwuxna8ycC1WyNWtnxXzJg5BYBap48pvxYdoy
#zLc7vTvXyeUjZaZu9Yuww4a3MEGfHuf8eOKaFQldWrRV5KwJHRVxy4209q+rF3su4spquUnbxKad2FcS6de0/+2OOgBQSwMEFAAAAAgAAACcXctYlSC7AAAANgEAACQAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9TbmFwX0Fzc2lzdC5yZWdVj8FqAkEQRN9Z8B/EDxA95BLIQUQQxBw2MSJOCBI3YSHMipu4+vPq2xEiMjTT1dVdXX0+LSiIbCipqeiQkfNtreKXHUcrY9lCVIo7vMnvZAtxFD/Qo+9r00qxYsLUmSUfjJirl4meeRXPeTHPCP4lX2rWrFXLrcxU/DQv1b5y
#gXtvQb0/O5r+KH/vJKh8YMtP8tkwgaGzezdElXPz9+Sw6/ZodStfpfnm1i5PdtRpesNjuun2Bv/3NXEBUEsDBBQAAAAIAAAAnF3jwPawFwEAAEQCAAAlAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfU25hcF9MYXlvdXRzLnJlZ42R3UrDQBCFz7XgO4Q+gOiFN4oXrVQEfy6qVaQrkja1CbRJSbZ/Prz67aSh1guRZUnOnJkzZ2a/Pp+VKVeiQitVitTTWBNilbxKbYh0YTNQAY70BF/CZuAcfKojHXMOdWD33CpyxRpqSm6kB0Nz/m75bqhboBZ61QpeqeWFDnOLvv+IVhrR
#b8wJubF5jfCabiMp+UvzFOaYWH2Ndxoz6tbwM+6HRYbmwZuD4Hqga93g+0VvulSfLfRA93oE95mgC3Z8gzdP99g8Od2hGPwV+Kw5p/2NOvQWZJTm1//an0N5zdRT225gnNrULm3SEZFEr+awtbfVZqcdc9LSBXkr00h0Zu+xOyd/1LdxUm1f+wqmeZ3/KDb3G1BLAwQUAAAACAAAAJxdYank2tkAAAAYAgAAJwAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1N0YXJ0X0FsbF9BcHBzLnJlZ9WPwWrCQBRFz7rgP4h7pZsuuxBJsbRVSWtFjIi0VgI1U2LE+vPak3El9AckTN7c
#e9+7c9/pOCGn4JPAni1NUlas5bZUlBxkEtVcFMRN3tVL1VxciO/ocOvX4CaeGX2enJmyoMdYv1Q04E085tV7SmYNfOm5Z6nbSuZFxw/vQe+zlnGZLdNvZ0fdX6hfJskYWb+jS65S9yf88iMX4kzJPCZsmSaYoIpvV75c++2s575RTLH2v2SjT4t72v/u98zQTF3rwumu9z6PuidxwyEPbj2RTyNzLRvW5w9QSwMEFAAAAAgAAACcXWQquJKCAQAABAUAACoAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9TdGFydF9SZWNvbW1lbmRlZC5yZWflVMtKw1AUnLXgP1y6luLGjeJC
#SsViq9KHRYxITGIbTNOSpK39eXXOpKmvLsSdyOUm97zmzpwT8voyRIwUIaZYIodDFxFG9OUokGFFT5PRmNaUtsM14xmjMe2U9gHq2OfaxY72Lc5wzpob3KOBAfG6tC7Qpz1Aj+cuPL4vcUrfECeKe7giXkLUgDsivoeOrIz+nPuRDDx8Zuux8hkz1hk343UnDjVyiJkVSU3A6IQrUmXE3ZO3WGuo4Zi+pTBCHErNx1UpO6LaPsasdXjic6V+PfCUiI8j4lidc1KSKtMXM6ebEvXTamfMddRU9jRRz31ysrjl+9Kc8rkn3KmQks1Nc0bKOVRRq1rIZ8gBmfisH6mX9Q3z/Av7
#JXkaaqmjRJkQb6E+2Z2FnsbRzpH4hutzfevU25xtg3Nt89zhu8FYi19A84/O/ffatil517ti3Gbka0oZYwHnmklRqtxQM7XcSPiFvqbiX6i1v86cZ3+joFLdIv73aJPbqjNZkzXqT1S/AVBLAwQUAAAACAAAAJxdnknZLcUAAAA2AQAAJwAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1N0YXJ0X1dlYlZpZXcyLnJlZ12OwWrCUBBFz7rgP0j3ikordeFCQkWxaaEpihgRi0ECmkBSW/rztSePrspj3tw7d+bOXH9W5BQcKPmips0rGUdrNR9UfFt5VM1lpbzNUr1SzeWF/J4u
#PV+LmxAbZiycWbPjiRciJuYdsTlSm/OsmpLYkfAmjmURF10rvQs3RcG72V9ysisTp/+qKVPre/klzMXiwjiKz38+qfs/w72V9x5EtbUHo8+QEXf+Q/HAv8c23H/rRY3PuzsyZxJ9mi2ZyphO6PkFUEsDBBQAAAAIAAAAnF2HfVbw4QAAAJwBAAAmAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfU3RhcnR1cF9EZWxheS5yZWdVkEuLwkAQhOss7H8I3l28eBJPsrKL6CE+guzIEtYogTGRJOLjx6tfJgMqYXq6umqqu3O/RUqVaaNcJ5UKFCrRjlqpSoUuVL5gU1AODrSEL2BT
#cAbu6VNdvg+13Ol7j9K/SMAb4laxjrJUA8fFcBWVAzgmHrzOgi7O6VffGtN9pT8NtcA1BE01By80Iw9luHO8K6aPXTejCbP9k+f0aTij9y0NfkcUtT6Df9/J4HxmHuvnL1yX+k7pYYlX0NrN2IZ53eW5Qd1vj2fCLG0N1PH6CLb+myPn/sMLi6Zxqcie2gdQSwMEFAAAAAgAAACcXQLEO6ueAAAA8AAAAC0AAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9TdGlja3lfS2V5c19TaG9ydGN1dC5yZWc9js0KglAQRs866B2kB4hatGwRUQRChPZDZISVhBQJGoQvXx1dxGW4c+ab
#mW++nx05T64UvKkIiMi4Wat4UVJbmanmUiEHbNVL1Vx+yiP6DHxdOm0cWBA6s+fElI37ImnJWt4Qm0ckKs1041DwcMuKVM7MEyZcfJkejcvZeLT+tVrsn6vepdCe2p5j69tjbl/q7ZX52Bgx9K7e/7ImflBLAwQUAAAACAAAAJxdCXG4htEAAACCAQAAJgAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1N0b3JhZ2VfU2Vuc2UucmVnXZDdSgJRFIW/66B3GHoAyYtuCi8klCAysVSiI2JpMaAzMDMhvrz6ebSk4XB+1l5r773O3m3HpGTMyVlTkjBgwbexkoqCjZGObCrKxQkj
#+UI2FWfiGxpcuy65iPsuZmTM+GCpNuHllDuz7hEv5EvPg/6dBx7NeGPKPUP7D0Q9XsVDtR1x8H6ma2xMO/KBJx18WjW3Us6XPQL//xKs96OiiP2qmvNQ83V2FegbO8RXouqUVdf3fS+jhw2T+JMrp9D0bOlgHZVzbuNszqv5N6ffvQdQSwMEFAAAAAgAAACcXWbzX2fqAAAAwAEAADEAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9TdG9yZV9TZWFyY2hfU3VnZ2VzdGlvbnMucmVnZZDdasJAEIXPteA7LHmAYi96Y+lVEVqKvdDGUhqR2sQkIAnkh+DLq99OhBBkSXbPnJkz
#Z+Zy/lauQrFKdarltFKilFitRpVORBawOagEO23gK9gcXICf9KAZZ6qJfc9WUehPex3JdVqS+09NSVWpA0pO65ue53PTCYhl5sKR1+IhhfUuEvr7WIJmhVIGqoxr6dBwB9b5V2/6oPePdnpVyCQr0Ke+wCHqC3DE3XvoTC0hcu8v0ngrEXotGT6/gB/vwGsO3vy74fj6lJyteQv0znuYej2asNepR3uLqXnh31lFrLlteTiPpnsFUEsDBBQAAAAIAAAAnF0tvRawEwUAACIXAAAiAAAAUmVnZmlsZXMvVW5kby9FbmFibGVfVGVsZW1ldHJ5LnJlZ8VY227jVBQ9z0j8g8UD
#AqlFQMULiIeq7agRaRrFCdWIjCrHcVsLxw62k8zw8cDa65zje3Nh2kZRknPd17Uv9r//3KlQxWquErVRmXLUSAXqEWuZylWqPmHlCrshZgnmjvod+yl2Q8xjzH9S36nv8flSfcHvL1jr40yO/3O1xEeorvAbcGWu1qSQk4fwfsR6T13i98HwEBkifNfKw35u7gmdkDzrMgvXP9S1+g2Svlf36kJNQGGE2UCNMZ8oF+ORmuI/AY8ctzzwCbByA0o+xgno6L1pg/oU9FY4IedFlrr+02c06uFXtPlA6b4C/xg8Z9Rqjvmv+N1Q27n6mfYrPz/UbDnGvRD3Ekowx0qgPsKqwjGk
#TD5+xTYbeukJI/GXByli6pVTR1n1MPaObK8h5RbP+kCXtU9Ty6tOHe+Mhpcd+l0a7f6/pW9xM6IuglSX/ANQfjKI9EFFeIbkKNq8tCWrPO8pTwCaibnhMqpygzCxdFXi6t1uG19jngGvPq25BKVDLdRTC9wTmde0kaD8zyKGvyZaP+GEXXkbq4kUS2BOxmPMhqD4+XG3S7ehwXVCDuKFv4nA19ZxO1+r94jxkhMHPv615yLOQs5FO8FWRNv4BQWx0emeVMbMRfkOOseyhaAhZV6J6X2bIVxTy4JaZKTEdGa0iXlStMn2Rs1L6rhLs2YusJo0o7ueCYb0U8jxIbHgMgfPmSOX
#hRQil44Mwclf8EhY1KiuDO2wmsvuBGuyG/Dk4VXpVr3D2h20lf2XqEpd8maVdY0kHzFjLe0izwpt0XeMkcd75/j22blIB7PdxmedyOlDuwvQ6WN8g/8L7PVgg6tX0rzEREj8TwuPdEV1ibOI1XrDHCBnFkRkuhNZZ4bCDTh87LhdUt6dsc9qKK3m+rIHbfa3YaOGudQ15VmLT+lVZU3X/pR2WYFuTgozdsV5gQhbETx2uw7OeTgd83Zw9P5Ud1K2s0qLjtUzXdW8gmhrifsK3ofk/nhAHmz74twgaM2qIda7Nk8YCX3+eTHQRvA+VnPBN2OWXBQWGMKSM9LK4LsJcZA2pNc8
#qlVyYuzrgfp+d6p5VXD3jp3bHLy1zWUlNTlVd78acQltuTKjb3AjgHaewea3r9CPhqD9gNGIPIJKpRlgZQGJRdtbnHHhoQnkluo8NJ17YiL4tLBvuS7nBkRhQjv4xOu8005lTmjHs7ZFZrKxPEM2bSkcxAcP1LCsou3IfAvc7ZNdLzEbUGpbZZoIGTyrU9t6NhNKRp0xM+TmidEz3ULG2YIoi+iTR3jXVujIxGrb1uITn31AxLtp67ndN72Uzk3749P2YCmtJN22xy4uMv1fTiTFFc097tn4c0zeeuBTZbXTk65pWeuT+g2NdY9zyzhrW7OZ2ZZFR1zK4nTUtWNgTUsntpSa
#J/KV9bsH+lVdtkfdcms/6lAChxkwUycYtaXT75HEvieNCnvCGA1MPNsanPBJX/uyi5r285o7QaUuZ6ZXtVV5xnubyrump1rtOWHO8EApYW4qY0PL4XfEqdZxVeliu6Ruc7ZvYGwktfXqsn1TI1sZym675N7szre/CXLo/YRIr8qr5S/1ewvsWnR8qNWK5xA3Yuwm5q2b2KX9pH9aZNPn3xa1Ua8zT2z8HRTPK9om3e+lSg+0476J1MNs+R5fidObVp9Xz5C6k9DPhdWo2P4EY/u97Z3djzX7NOvvFWUq39vWvXJs7e+44mLNP1hv/XTxH1BLAwQUAAAACAAAAJxd0sal+b0A
#AABIAQAAJQAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1RyYW5zcGFyZW5jeS5yZWdVj28LwVAUxp/XyndYPoB44Y3ySkqJNEYyaWxYcaeN1nx4/O4s0u10z/PnPvec13OpWEahEuXK5MhVpCNcpptSFTAD1BiUgB0t0FPUGGzAHTXV4tRVK2utoUa8WWmrvjzyXNBEc7CnGb0rnzvRgcxcAWkRzJjEPX1C9kfz9T+bT94dh/Ub9P9JfH44wVwo651WqtUCnXE9YDbljA2msOwOPuJdSm/wXqtpDJMUuHr8nZd7h+qWW/5O+7uxrTdQSwMEFAAAAAgAAACcXTa/gr/8AAAAwgEA
#ACQAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9VcGRhdGVfQVNBUC5yZWdVkEtrAkEQhOss5D8Me8ktmEMuhhyCqJH4APNQcUVMdmMWZFfcXcU/n+SbHvJimJnqqp6unv78mCpTrkSFjirlNFGqDVypSnudYDqoGVFB7PSMvkfNiHPiK12oyTpTw/Y13KNqcrw6tjNSj1cVqNI7yGmrNTg1F0f2Do9vxoH8WeIQPEIc3p50Tu3U2AM7s1ovnCk+voOF7nRP13OtNKCDtm65Vxpyt9H6GqHGekDr0usUfmLMkGqvVC/M+w3HWP/n8/Sn05hoZnX83yrL25CztC4ifEr8/A+CVoNr
#uD44Bx+sTpjjmLq+ZmJqpBvQ0SaeqGXz/V2XP7P2+wtQSwMEFAAAAAgAAACcXaETAp7QAAAAqgEAAC8AAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9XMTFfU3R5bGVfQ29udGV4dF9NZW51LnJlZ7WO20rDQBRF17PgP/QHRtJcSn2uBUXxIVpFVCRppxKQBhqhiPjr6so8+QNyOHP23ucy++f7no4dG3oODEyoibyqDbyz50NlabeT9fIJd/b3djv5Tl5xQmYcc5TykcA5l2498MKClRdr2TW38hU34pona8/Wqwca70WVBW/iwYjmyK+cuuBM/MmcGWv7U7Pxv0BBmXCwRvut
#qNFPxqlorGtRJmrVI7lvzhfP/+610uXMmPt7mbxWzhWqIfFcHHTVJjWolzoddwq1Tdrbyv96/QVQSwMEFAAAAAgAAACcXYHJRTaaAAAA7gAAACgAAABSZWdmaWxlcy9VbmRvL0VuYWJsZV9XaW5kb3dfU25hcHBpbmcucmVnTY5RCwFBFIW/Z+U/bPsDxINHDxtKKWlYkpXEtk3Y0azIn8eZKaXpzNxzz5xz7+e9xlJzwvGkIcFQUqnXcMfzUmcs1Yo58YSVdC/VitfifTp0ddq0IrZMmMqzYc+QXHlGbMZSPGeh2lBICe4wwXFRypyDeKm6YKS34Rwn3tjF1JT/PTP5fHRU
#+nsVQlbGUbflIZ4yEHrCb6+AL1BLAwQUAAAACAAAAJxd8imLlHkEAADqGgAALAAAAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1dpbmRvd3NfU3VnZ2VzdGlvbnMucmVn3VnbbttGEJ3nAv0Hwi9NgNpokCZIWuTBtZXGiBULVtygqIKApm6EdTFIyor68W3PnN3lTaRjy7RdG4JE7m125sx1V//+80lCmUlf5rKUWDw5loGM0BdLIpGs0NPCaIjWHG1P/sB4hNEQ7RnaL2RHfsLne/mO31/R15Ux6XkyxWwPa8d8lvdaonciAdpm3kC+yjnph/idYUR7fRmCwoC7LzDeR4+2Y44p
#PQ8UAnz8lC8fdCfkfsm9ldMDfHV8xFbIX5XKwwztHWOFeSZ2ne7zA/eZgcYyt18MTkb4DIjTAH0q+1/yTt4Drz/li+zJCbA8RuuDfET7BKi00O7hOadES1CLsLYnbewb4H0OamasV8KqB3oLzIgoS1LSgo7O2W9G94lrKBectQJ9n5iM2P5MXrfAx0JOQSMg3qeUokhnW57LM2r3Nd5apHEKyjpzS97gd0mr6MsvnJV9nhXs4ahWO3FqKUVEzbw41VMXfYpW8mhxfi6v+H21Ac66x8pa4lQ65GLAfdcR3VyLmVcrOsZrp5TAeGSms6GNFdp3jp4fU02rBgPwldjezK/O05nO
#x6acP0htIP6f2ECLUWpiuYvQs4u1F+Q7IKqZ5h3HXxB9IkbV40uxu44+fsf6pIRywl0COSthWeddPn9XaC8YXeOKOP3YPe71hh5n5Dm0GKtMo0a8y+TC9Qzj0W4yGbIcZrJrl/aQWE7i1Kset/42y0xX3eMFvi+xx893sMfLO9hjk+ziLDS/ct1eZ2ip7Q1pMcV88BDsNJ9ByxxqhA/ofQuu/VArq7PgPFZXXXu9aJGPDh6RWBHLA8YJn4gPKUHI3OsxtmdSmVpatad1WB9jF+RokFbFozS/GL1NiW7Canthn8MbZYsjeYu+T0BIx5vQ4gmljFADRaQQUgMtSmyizNSuzGKN
#6mZOz6m3gZvE9RXrAg9oK0+Kct+eZny83Xd+vU41YzzeSdQpydOMZe/StrQ+MhQC2vTMVn96bsgoOwvsVuTKXVtRPsTsZ6xWVxQlV8mcXJvkig75bJbmkT1zNE25OutsVeh6K80gl2ehJ7Ts/PmkDWqejRgu+sXy9J5tpt6PehWZqUh7pxDDPqLXZ2unAreqXNVkRVB35nDoLyizyUUmC00Zh0NLr5iTlryDGlfcIj2B9Y1JXecdcvSsdv/71m47lVHlWaVaOIL9Gr2oFzWhBb9Qd2yTo4m9O+tf6isPJyNl5+vbqLKKyJbt7jcifGbrqIgeZ2aY7N4Mvs3XSLcTX/JoHJew
#uFmkySN1CDz2gMUh3tt47mHsABK1bgmr4uy8jE6mfdbXTqo217nbcoPi5XLW3ZxXnf/dLdn6iWps/c/jTYRP7xnde+2zj8hcpXtTOU6tHbobYVcrvCVSmUyK33YD1tAB3QmlConqVWWcMKqUT9XV+tc554zuKluHtLrcY8B1mSzlleY2L4tozkO2C/bxzlbbnv2fJE7RC+VvayX6r8op9ZBw5rdua791w34XKJdjvkPXybt+a6qydmow6FrZ4xyC/wFQSwMEFAAAAAgAAACcXbuet8e8AAAAOAEAADYAAABSZWdmaWxlcy9VbmRvL0hpZGVfRXh0ZW5zaW9uc19Gb3JfS25v
#d25fRmlsZV9UeXBlcy5yZWdVj8FqAkEQRN9ZyD8sfoDEgxfBg0iCIHpYY0LIhBB0lQXZldW4+vOJb0cwyDB0V1V3Tc3f7xs5BStKavYkpGRs5PYcqDjLPKnmolKc8KpeqebiQtyjw6PngVa8H4yZuPPOFyMW+qWiGS/iBXP7lGAtWetZ861bJjPVcWlf6n3VAvfZgn4/TjTzhfp9kqDziR3bmLNRAkN3j75Q6JzZf8aEbRPmooxn69babB7kB7J13F/Rj7/6P93bD5t7AVBLAwQUAAAACAAAAJxdnpe3TrYAAAAuAQAAJQAAAFJlZ2ZpbGVzL1VuZG8vSGlkZV9IaWRkZW5f
#Rm9sZGVycy5yZWdVj8FqwkAURc9a8B8kHyBS6KbQRRFBELtIa0txRMRECZSkaGv056snIyhhGObdd+eduXP+/6SgJKOiZk+PlJytvT2/7DjZGekWqkrd40N/p1uoS/UjfQauLp2454yZOPPFkiEzeanqlXf1jDfrlOBZsZFZs5KW25lKXFtXsq9eoJ0tyPvzRnO/1G8nCZKP/PAdczZO4MXZgy+UknPrRUyYmLBQZZGT8GxVx6mMp/iX+3q4/avZF1BLAwQUAAAACAAAAJxdWLtfx1sCAADsEQAAMgAAAFJlZ2ZpbGVzL1VuZG8vUmVtb3ZlX0FsbF9Gb2xkZXJzX1VuZGVy
#X1RoaXNfUEMucmVn7Zbfi9NAEMe/z4L/w3HvkSRtaqL4YHstivaUU+4QK0faJFLU5ugPeof4r6ufmavgHb7ZPgRC2M3szOzu7KfTyf76eaG5FipUa6uVjnSmUp/RrbTWUjdohljnjGrGRzrHvsQ6Z7xgnOiRQp6HeuDtKboTfFb64nOuXPtRL/SKlT7oUq/1RgM9532pMe8Btpc6xTrRO2wjvdcF+jPXjNlpxo41K9aqWHOiuzFPWGGDx5JdF9jvRjhhlWui+Orxm8XWvGFOrW/oN8y41Z4qR1MSwxXSDGmi7+qrSxvhP1CHqAJO11fMKMAS00zqQyBWhvQY3yFShm/KaKAe
#PpF+6JOTOOa0c2IvOXOF54K9pkRXojvWM/qtR1roia8Zuz3z9odxS/M+zcKj7ROJ5V7FjhtiXP+D6N9PdC9ra+LceNR28lXDWRcQjuAVe+7E0MzQ9PjHGuseNHPXJchTl2J0IT62Ro6U0ldt5h6U5r4yd8sqdrYc76ZnrrFKkTtQDJ2wcYxpxnrq2WWEU949pIS4rEZYBbF5EU/SZu6Bae4jc8fMWTmfZjPusE/lzb5bRrGAbIndGFfIXaSU0xe0AI+cOV1aim2GR9d5thlrNCM8R/SWj+HubnDCE7pUcsrpjmaEXwDFDl4J9dZmWO6O8B7uPWObS/RQ+bmPGvDW2az99GXj
#v112h839tmC9Uc39TpA56QR9uKu2pZPOdxW48oob+T0ix9pWgkPS3Efenu9+l7rxOVtBqOcUOk4w8Jtr4fcCqw4zxkZ55rU1cM2U3m4Tt3ffyme2OXtImv+bs78BUEsDBBQAAAAIAAAAnF1+qTnY9AAAAKICAAAoAAAAUmVnZmlsZXMvVW5kby9TaG93XzNEX09iamVjdHNfRm9sZGVyLnJlZ92QTUvDUBBFz1rwPxT3Sj9spQvBGlsUbYQqBjFSpK0S0KSkFi3Sv149ea66diePyZu5N3PnvvneJGTkTCn4YEGNETNexBa8U7IS6ctmVoV1jTv5Ujazzq3bHFD37LIT4oFz
#Lu25Z8wV10T0vMcMvSO5C2LZlBu5Abck4qOADNWcqF2oXvDsxJRtd6kKS/8o9ZDLb3tJVflkzmtwWjGV5sqegjfxpR2/aMyTyEwPc7OJWcqXbzjjlCNV6rT0tm9ENOmaHcpFdMy6sk2jYgfiDXvaon2/Dft6rHkMmzjhmD3P3zeThPd3nNZydmw1DZ7/+8aq+AFQSwMEFAAAAAgAAACcXTpuG1jkAAAAeAEAAC0AAABSZWdmaWxlcy9VbmRvL1Nob3dfRGVza3RvcF9TcG90bGlnaHRfSWNvbi5yZWdVkEFLw0AQhb+z4H8o3iulWmkPnlRQxCLRKsWVUmOUYElKE4ki/nX1
#2/VUls3Me2/m7Ux+f+4pqXimpqOhR0bBq1xDy4ZPmTPVUlSLe9ypb1RLcSUesc/As8tOug+cc2nPnAUnzPTLRFNuxTNuzDOCseZFz46lboXMlY65ea33vxbYni3o925FrK/UtycJOn+wZpXmjEpwktLuglNvw1vaYc2F78SO6DhV6ZymTXO0XBsruRWPaZs9vhhan7tnrjZhTJ8jDo0jsxgn8n2/Q/9CYfbEgXHsWVqZp1PIfet2rB59/wBQSwMEFAAAAAgAAACcXdI2YnW6AAAAOgEAACkAAABSZWdmaWxlcy9VbmRvL1Nob3dfRHJpdmVfTGV0dGVyc19MYXN0LnJlZ1WP
#wWrCUBBFz7rgP4gfUNy4EVxpS0HrImpFmlKKiTYgiSRq2p9XT54UKsPw5t47c9/M5bwkIyehoKaiTUTKVq7iQMmvzJNqJirEbd7US9VMnIt7PNI1WjyEfOeFsTMrPhmy0C8STZmLF8ysI2Lfgo2eNV+6pTKvOq6tC71vWsz9brF+Rzua/lz9fpNY5x/27MKejfIR9un413dwGMllnNQm5sG4zT/LluHeDgN/q4NDQj/c9T/+bmzyClBLAwQUAAAACAAAAJxd686B6hICAAC4BQAAKgAAAFJlZ2ZpbGVzL1VuZG8vU2hvd19HYWxsZXJ5X2luX0V4cGxvcmVyLnJlZ62UW2/a
#QBCFz3Ol/geL5xIlqBfaqg8RpS1qLoiYRFVdJcR2AqoDEYYAivrX03472AaXpOpNK9i5nJmdPTPr73cnGmioSCPNlMpTR7EusaWaaKwFlibeAdoI3dMx/jHeAfoQ/Zm2tM16rEf2e43tSH3L5+m9ekpYcZZrGXOA9YYMl+yTIlMbbQjS00V2Vqgp+xjbEJyHllomd85nfdBHavukUzXUpe4O2oF89C4VNNED9hHZJtTSszwB2AQ5tUyp6XugWnqLfIutbus594rBVblZrB0qqeopUg29qpd4emCqWCJ8EdYaqBpyXS/4/6YvVmWF3AvjMtYVTLWQ28b40GJ96nNsXKEd6Rop
#RPKt1pjoN2BmxkakV8bzau2UON8FEbGfPcj+mfF/vca466mnd+iJ8d7UHH9i58XWAdeJhLxLbT061RMsM5uMPpLDXHDeFLzrleN3UpzhOtjTuZ0TbfRvT4f0YZf9VPvsDXwteGlaBw+p0NcJ9o5Z9jkzpJ4RZyy7G6g8xa6r65NTntlg456BsXdj8xdahUE2o/lMBgWrZU7zLjfwxsR+tehjw0x/s4MVZm+duz+NdjzG1NIBNyL+56j6vVEtfL/OH2XI5RehbW+1bzGVe97V5ssqv63/+7oqWW0+mHl258qDk79CL+h7nKHDomfnRM0LVNem4G/6uZ1lWOHzt53X9y/fgvy1
#u98PUEsDBBQAAAAIAAAAnF192dWeKAIAANoFAAAnAAAAUmVnZmlsZXMvVW5kby9TaG93X0hvbWVfaW5fRXhwbG9yZXIucmVnrZRtTxpREIXP5yb9D5v93BoNtGqNSYm11VTRIGhM1yiyFyGlrGFRIE3/etvnjrvLoqTpW8h678w983pm/PH9TH0NFSvRRKkCNeR0gy7VWCPN0Ozy2kdKkAOd8j7itY88RH6lFa3ye65n9m2hO1HP/AXa4/yCRZCh62rrHtsbznHh4xhpaKhuFqWjO84RuiG4ACm1uD7CJ7x+JKtzXWpHLTJuINXVRG4Rexc54kzwNiaLtvmJwA64p+YpNfkA
#1L7ecf8KdkPrqqqiNapxeqlrveZb51blb0xOXtcBV7XbJiiPqKDp0odN7Cr6pgvL8q22FZZiXOqQ2wdyaeuW/uSdec85wLuvLjTLENzM+u9ArGCd0iHPku9RTJ2J9dFbn+CrTU4Ora/SYb0NZmJ9jPXGuJn/1hZ4qoGIOa+WMHZlnN2WWPITEJBvn3ydzcWU94FFcsZat1TLonWqF2gmNkc9bh7TJfM78J5fz8m4iOFZb9PZgdX7mPMDHdHXGqfvaY37Hj2q8+pZPyLDps7QN0xzSMwO+STEeJiISIsz7yehPG2LEx49qTOyvt3bzHYswyib63yOo6KfeTcvMmZ30DusPpvd
#KfgBsX+PtZApKnftT619Bx2T1QCXYP/YamOp1T5vv/YfZ8iH/xzHttk9swmXbOHTPVzcxP+7i/lGNXmfZjWHS6Z9jpvBtctwnYKta3DTAtUy5v+GydXMwxyfb3Ke2b9sfr7b/vsJUEsDBBQAAAAIAAAAnF2oRlxN8AAAAKICAAAjAAAAUmVnZmlsZXMvVW5kby9TaG93X011c2ljX0ZvbGRlci5yZWfdkMFKw1AQRc9a8B+K+4ptNOhCUIqiaCtUMYiRYtJGApqU1KJF/HX15Lnq2p08Ju/OvTN3Ju/7K6GkYkrNGws6jJnxJLfglYaVzIlqaVabd7hVb1RL88p8j212PJts
#hLjnjAt77phwyRUDjr0nDL0HaueMVFOu1U65IZEfB2aoZ653rXtN4cSU9e1SHZZWNO5Qqa/vkuryzpznsGmrtJ4re2pe5Jd2/LIjHmVm7jAX5aKUDyLnFCH6HBDTFWdquWhXNvPbZZ+efE8U2xvJRXKZVYV4av0nD+Eljjhky/P3l0nC/8dhVt+qOsz5/y/Wxg9QSwMEFAAAAAgAAACcXSdngBQVAgAAwAUAACYAAABSZWdmaWxlcy9VbmRvL1Nob3dfT25lZHJpdmVfRm9sZGVyLnJlZ62UW2/TQBCFzzMS/8HyM0UNvVBAPEAwakTaRmnSCmFEU9slVtO4itMmEeKvA99O
#7FyaKoIWraydmZ3L2TOz/v3rVKn6ipVppFyemkr0HVuuoQaaYAk4TdEydE8nnA84TdH76Dt6rk3WUz2x7w22Y3Utn6cjfBJ9ICLVLZJXRB2qg55SqUPmMlcDrW9eF0W1SDfsA2x9/Dy03Oq7Sl+0r0+g+6xvqqoN8ibaoVrobTAE6CF7RrYhaDqWJ8S3h5xbptz0Ol41UIb6wU0q2kPewb7L2tA28hbLSVucv0R6pfdm3dAL1jb+AXvAXtFH9l391FdD6ZN7YmwmuoKrGnLDOHc3jUGbGRtXaMe6RoqQWoY1IfotPiNjI9ZrY3q+Kkusv8MjZj9bw/+ZdeB6gXPXVw/MKawk
#1u0x5z2rmFgPXC96ZJ5qi9G5nmEZ2XR0kZzPBTe4wd91yzE8nNVwPezo3OrEKx2sg7XKHerIB+xVzmowE1gPj0DY0in2plkOqBmBJ6PGtL+hlifZ9XVxdpbnNly5Z2j83doERoYwLKa0nMpwxutdVstOVzlPiL60+BPiemD4uy765Ftk71+jHZMJk9bELyP+btTevVE1ztbnjwvP6X+hYe+1azH+PW9r9XUtv6//+8L8AluLWuPizv6a6Z/7T+h9UvhHs66dEzeeebVtEh7S0c0iw9y/fOElwsf8Eco3774/UEsDBBQAAAAIAAAAnF2CX6lR3QAAAIgBAAAtAAAAUmVnZmls
#ZXMvVW5kby9TaG93X1N0YXJ0X1VzZXJfSW5mb3JtYXRpb24ucmVnXZDBagJBEETrLOQfBj9AcsnF4EmEiOjBxIi4IhJXMwd3w+7Ikp9XX7cKJgzDTFV1V9fM+TRXVKGtSjWqFTRVrj1craRKvzAD1AgqwUGf6BVqBBfgF3X0zHpSy/cr3Lu+3S/oSGXufYU2OnAPnDYv6AePL3yP6MZH90v0GrL5G5TE3foK6sx/qTeNyLTQWn3NyDsFTfQBnjF5AM44S+3obdwjhxn7tAq+vmmZ/r49w8+yVD4t/Xuped4TrTxJmySR7py511cOqdv5Px2oTLfOtnpUNc5v1fXfelzmdQFQ
#SwMEFAAAAAgAAACcXd9zSxjEAAAARgEAACcAAABSZWdmaWxlcy9VbmRvL1Nob3dfVGFza3ZpZXdfVGFza2Jhci5yZWdVj9FKAkEUhr/rwHcQH0DsopvACw1BkLrYNJEmQty1lmI2XGvz5bVvJyhkGOb85z/nm3NOxyUlkZyKhpouGQUv5mr27DiYmeiWqkrd5UF/p1uqo/qKPgNPh4t0H5kys2fFMzcs5GWqO+bqBffGGcG3YiuzYS2tMHMrcWNcyf71AuezBXmfVrT1Uf98kiD5mw/e05ytExjZ++UPUXJh/JQm7Pn7a2LO9WreJJX6DWP5+7RptGpoR5NoOddpx/9z+bdv
#e38AUEsDBBQAAAAIAAAAnF3ccgJA/AAAAKYBAABVAAAAUmVnZmlsZXMvVW5kby9TaG93X2R1cGxpY2F0ZV9yZW1vdmFibGVfZHJpdmVzX2luX25hdmlnYXRpb25fcGFuZV9vZl9GaWxlX0V4cGxvcmVyLnJlZ1WQXUtCQRRF13PQfxDfjco0X4LsphSlgUYSTYjlLST1yr1lRfjXq9UggQwz5+yzz8c+8/M9YMKcMRnvFJTokfJsrOCVnE8jLdmJKBOXuJHPZSfiubjGDruebbbiveOMC2tuGXLJFQlN7ZCONpE7pysb6Mu1uWZgvBcjHXs+2juze8aTEwOb6oId3szI1TCX
#39QS7PLBgmlU+scETrUFL1H9QtxlxMxYXzRyWrrOmcatR+alqsrE43XvwJeRmveEfecfeiru2xK19Q7Uv0ddr0mVhn5F27Kiblbi27Ay8a2y4j7+0TFHlONPz5y1dO5DVFBSS+42y6i6/P+nv1BLAwQUAAAACAAAAJxdprW/Vr0EAAA4GgAAGAAAAFNjaGVtYXMvQWJvdXRXaW5kb3cueGFtbM1ZbXPiNhD+nl/hupN+6AQM9JLppJAZIOWSOZLeBCb5LGwBKrbkkeUDrtP/Xkl+5SzJdpL2qsxkwH52tfvsarUSwxeEPbK3DoGPo5G9ZSy8dpzI3cIARN0AuZREZM26Lgmc
#PcLrgzPo9a6cAwh8J6QwgpgBhgi2z6x0SE3Xh3a6CvElYj4c2efz8ePH6/GKxEw+OS8QL8hj25F92esVzxboK1ySKcGMGzSy7yDabFnx+glGHPBAPK75kSTfygoFBQsGKIvDOXGlQyN7ylVB+sceQ1rFHn2pCpfUjH2f7KMlBTgKAYXYPY7sJY1LiAlwdxtKYuyJNxmuZOeShAGJuAMz4EclwcWW7O/xEkS7FaDZ25sz+X44IdSD1Ept+uv2iAHnmjtJYupCi3sN/CmgXoKTsL+5cKY7/zD8SJFnPQC6Qdz7XgmSv+0+kf0tXCOMBEXRKUKiTgBWEoeRPY4ZsZ3G8J9bYFWq
#h47S2FPMD51Okmw8LNTqdBTuWpkaQYd1uH4EAWdYCnEZ20x5BqsQnk+xhAc28Ym7s8QnY84rRv3kQms6u5IgFSMPMIrABlrpUqrlpa9yrFGqSGS7dDGIKFPmFVM0SZ0KWYLoClMqtngWZetr0Lv4cMH/9a8UDBYsTokfB7iWSCnwLTarlCY6jYJ6Up02xjXPB4lunxP/rZgmRVRQtbxInWdIIzGhKmtyYFEgTlKoxL34bioS1cqSTjwHK+ibC4y5wtzjNZFK9FVG4UdWQ1MrxAuzDXrH+00c73X53xu9fAZ+bKil2dDHmifTllS3mBOcKtT9N4Y6mfc7RVrvRqPAPYFwiyj8
#3qH7TMmf0GXWHOFd+wAO3hjAdPZ/JYJGbXkTeCE2qItefbwbLuJvGanJhRnvQkRrz4G/NLeY/2n2VGnz3TGE1BcBzapRxjN/Zp4lHTqy7zFXC3P9TZhOh9hvAnnu4LZwcYZg1E2ME8eoiJ+jNoht45U8PKWLw+GHkX7/Fq58Aph90xA4dHIDdftbHlVdf6RriBaQn2gA0xS77KRyUhq07GRbsQlTPlBVojEOw2RCnmyEGuJQaslkpqt903XEEsAPj+7uM8DQP032kmq+joztnpjjlmCZBHlnqSs5prNDpiTVUVM4SkvsQx2SQhPZs00d0WIIc18oCEOENyNbfGqzsPuXygBJ
#SgSBn0hnjczVOunJ7whFX7nrwB/7aIMDeW0wh2tmqhxtO3Ip9Nqu3Cis7cyllLY7b7J9ZUXxE1kjQeS9W77d0Y02+5wYpbS7qkfrCm7rUqsMe3LRUy/8LOqy+ypR4e5LWtAWMEAT4nvNpGbcYf+oXnEiNAWmgftJrfjpx8Pvk8vBb4bCWlhgWPPZDcfUJxG8I1/qK202yov6V317IUaDlG2XnDUthxjtkvN/lVM19aTa+2TLvFGbIsb7Nz9iGBqg0taWGXtu36ie1rY2kgNTe5MAkhan+rzY5Ztep01ixnjVTjqDyl1apR8a1NwpzgjhqaG5yM3Vqs3PX73LnZJ5A3rHCyU1
#POU1S2JZgZJnDa4TGlaC/NeEJNVOql1NU1WbzW2UGTNiAfke4AF6XDAKmbuFXkKD/sCrSu+hk+RU8bSMKt4OneT3j5uzfwBQSwMEFAAAAAgAAACcXar+RbszBgAA2hsAAB8AAABTY2hlbWFzL0FwcFNlbGVjdGlvbldpbmRvdy54YW1srVjdb9s2EH/vX6Gp8B6GxLLTpjAyu0DsNG2wpglio9n2xkqMTYQiBUpa7Bb933ckRX2LUoroJTF5d7zP3x05vycs4E/OPqQsXri7JInOPC/2dzhE8TgkvuAxf0jGPg+9J8Ie9t7JZPLO26OQepHAMWYJSghn7isn+5Sks/3zZBXs
#G5JQvHBHn8+/fDw7j6I1ptiXJ2hF1faoIL8nQbJbuG9PJ67zCZPtLlm4pzP4kVPc4Zh8x9c8AKlfuP5V2tZi1wkSSRp95r6yZuGuwDAs1r7AmLkN4gNVwhguts4p5U/xRiAWR0hg5h8W7kakJYol8h+3gqcskDuGLikILrnAhuDHxYEhcBnoy1PhYwdccbldccrFT/e9YplrbcaGJH6fS5r/dnysPQmnCmeZJglnjtLbOT4u0eml/dlfWKorGYBek7vOBoktTjaHCIzN1gpWzY4T8JJzK3iERQIiChtd5yuiKa6a6vXxFy7I+a2e6BW45CLAYrMj/iPDcZxLnfSzqtTKGd6+
#6+fQCZizvDkZYjBLLsE8erAafOVzVpAOsFsSr1WmZ1KnAyze4DCiKMG1MJeIx0pac1uRrOBMwamR0p8/FW4dqUqV/DCilpDphG1Lmz9dpxZaGVNnxQXD4g4FJJULR7OjydHEcmquN2TnrYYz0OETF+Q7LCJ6TsmWhbBqEAH8Cb4iftuWZ7HO09p2eM6rua7F/153AMxeqa49Vdhdhb6iPMaWKgc/xzi4ARj8sZbwXqRiFSJ+NvBAnjLeCLLdYhG3WJFtlXLuKr7maYxv/lO+NZCRtuWgPmIA5DQqyKitDP/E4ax2/Og+pQWY7ncESqVFwtzLzGyEqcM9lXDNvSau6w1TIerP
#UqTxrh0sNEFmoVPRoVEz0xpBtYBmdfZycbadbHC5wnUNGUYgmU5OS0HNrBl/eHiA/l7z1AX4fb1D4AW97SixEGsKCtR0qn83EfKJDNlkPD3toV3SNLf1ZNJDrBW6wJEcOPqIL4jQY0ut1RggaNg9/yhIUHODXBrfyTMfCCNSWltNVQjyIajZfCzEfzR6g9d6dpVGDhmrNE54WJo1yuNFboRjpCnH7c++oBAX80Zbu2nrBraEqyeuFflbfN30OwhOQ2Z1fYWpTm9G04ZvB3Oepwm3N5XnKjrf4H2ypNx/dEqsMihWDbNPMg+fzC3f4EF3iLDufjyE22DT9ETmy9EwR5jhSrJZ
#AwTd03+8RQzTqr8BdW8EMXcnGBzzgaNvVslGeVNCupMnTOa/GmIW7u+v9x9my+WfrpPdU+o9vNT9oW42HMYOEpm4VjrlyHWu4hViPqZZU3ZkToZK66w3EhyPtS6tAqzpW7inay5qL9T2acpQN0HqGhFmHNQLUNM2OFI0Ra7YcKUXsHPqdizurfoXZbOi0y8cNaRx5LQ1NMr6g7UA7Bh0xeJEpGoh7oEiKeheoCiCewXMcvCfnf5lMMukkMKaI30n65hAa9CR5WYnbtREz2xXrdUO+49Lvi9gRC6cUwprJSTp8rKhHhWHym47PQX4HO6nfijpPrlglfSdKFNFmHaSbNAofHzi
#PnfCro4eb1tuptN6eCDy9tlmhUSwrL73tKpvn2R0Jvlws6RfCX4CO0231IuA019JTL4RqiZmVdh2aVpikZsmg8ApsVopLD3tHXy8smp9jU/HyZz3mSP5IiCPvWIBWJRw0RYJm49zH2x2afjNRLN0f4DrT9k9QEFRBDfjIT4qsK0GWZnmudYjtzxPvNO/7jOoXeOQLDkNnlNXL/96oYNle8HQFN3JWHA/A+3eWNCu1cg79fzWUy2lSpxBHcpS7JvP63B5w+hBthpEKQ46MLNCoyR84/vRS+Njxym9lwbbO1xtwuTsgYhQzZjZvWRWemuHa2YF2qZyhh7QQrTUUTGk1l1xK0iI
#xEFro4h+sWWYk2w+qdusRl6byf0GKhEW+9bY5yxoWPjsebv76EFNcUh6tK21DNk8QNSR73gUHZwHLpxr6H1oi6FAcNwcu+9AZ8S26lVSG6QkZAK6n1cMPqwjxFS37iK8JBTc+Ho20V83YTvGd5Irz43/BQDHe/muPukeWXUn+ls+pNlJ/rGRmPo6nlZfkoqoFPBqXg/fv/ofUEsDBBQAAAAIAAAAnF0VYs0FqAcAACwmAAAfAAAAU2NoZW1hcy9BcHBseUNoYW5nZXNXaW5kb3cueGFtbM0aaXPiNvT7/grXne20HYIJOTbNws4EkmwyzTVAN5+FrYAmtuTKcoDdyX/vk2Rj
#A/IB2W2rmd0B9N7Tuw8pnUdCPTaz5oFPo649FSI8dZzIneIARc2AuJxF7Ek0XRY4M0Kf5k671Tp25ijwnZDjCFOBBGHUfmclS1E6nW9HK0MfEeHjrv3+5uzu8+k5Dn22OAtDf9GfIjrB0fsM8pF4Ytq1j1qt7Lch+YpHrM+oAMa69hUmk6nItgc4AoBb5sEJd0x/yxOUqhgKxEUc3jBXCda1+0AK8/sZxXwTduErUjRH5sz32SwacUSjEHFM3UXXHvE4B9FD7vOEs5h6cieFy/E5YmHAIhDgEvlRDnE4ZbNrOkLR8xjxdPfTO7Xf6THuYW4lPH07X1AEOgchWcxdbIHUyO8j
#7mk4BfYKyCntzmdOvOzr8qfmgM3O8ROhRKojWoVQUCsAltZ51z6LBbOd2uC/r8N2HOPpqzA/7e1ZfZ9F2Okj6mLfGsdCANVfBQstLin/Zu3trRHuaZj56R0KQFPavRR6T1DbSo/t2jnHyq8rxslXcDHkn/lkQgPlagPladYXzAVxV3bAmGY6iQMfHNtLLRy0zaDaZqMpcZ8pjqJC1voxjxh4xhWinhlixJg/ImEaYTnh5Y4g4XsznjRnoCLigbNQSomjplZgMSWD9bXymyMchD4SeBNCQckI5sBoAmWNEJ9gMVqEcJymYKCdnaEjIR9m31JSPQhcQie5zVfbpF6rzzhE/AB5
#JJY/NE4arUar5NQl32D0B50ZgQejr+iMYnSWZMsQN8szHM1tgeacNdUZTOBU2iC1kkoSBQepvS0NM8RCKiXxIMiLmRVAG8iP8WpCLFPDBq1LxvEarY0kCE56Oekzn/HXcuJSuOYIMsgEc0POWwFOwHKsXEe3LI7w/YuycipXjCvcp7aONuRSVbOHuMqFVwzOrRZSneYkzO8g4gVFYx9nTKXVaHsJ70PkErFYUmo1D74D4x2njhUTqJIwKdof4bno+cx9tuSnrv3Lz/OLk17vo21dQghegn38hdkFr11GM5hXjSBbl66939qsg5qP9dIHfYr7/IAoFL18xVp+GYYImpf2mkFU
#xbymeyFnE0hSkeXqjLVZJXP0VyrltSwACldtmnJ8DvUW8gOhsrA12ocFzqF4umFI5WXiyvIdhYRS+LpZvQ3qX2FvKDExlyo2F7J05Yz2xxEYrRR4a4tWUtPmlrW/AjRNaoaDtWP00oRWTqm0EpVipjZsyQrY2D8u1+sAU1lLZRZ/Yjy4h+hTyM2jBvwrqw5LizbXaFSkggGDGQQvoZf+kLiC2pYjinVGJ7I13gixFWrODmzkWK9ZMy5eQPNpVh2wWGBP/dS1ZSBAVq2RR3sYNDsUjC/GDPr6agyFtS2CQjpnMeT6M0p0C2hlRJq6AzBrvPYB62uDflYslBF3p3zJWaDy5IjJ
#8Cvoo+us85gnE2LrtHW6D769M6kBDjESPTxFL0S27zLqX8rbwPySNay+UaGgbOM4HSfvq/UCp6rkLiHNAFUJX6fu3NiR1STVCBWMMOkqnZAVgWQ4dtZq7pIVNXbGXPaoViRwaAEhvH2pAkz5tdpvNgSGAQNaZCiQFaJWijuMxwKIJwLXYgSMGwRwNFSPKeLIhQJy4fskjEhUTeAWzZOx9/DAmIelL6fdw+auYVKpcetxyRgwWXDvsUKt7Gzj+QpLukPqgNYY8WJPSKGgVV/1hdxGRTVOV5HE6+TqmlauWwIZPtb5ESylP++3WllnXpO5rGVoQ8twUpTIitUpYwN601gN0bsE
#Vl/j1ukBd4irXMNecGOTQZY0cPlxdIfuLblzKkVMZivZgBWaoTzmzBcOxTiGGzoWhD5WjcPW40aGq8cN6wuJyJj4SiZQnY/CyNgu7TSFDGPXlUGsppBt3S5jVU0f5XbJxo8PBxf/1fhxWNH+/A+nj/Z2uaTSVKre/+h+oZKLW3A6NKngQ1J55CgMVfGVn97A92rhryzEm9syXAZ4DKXV4vjvmHDsWRF2VZSbIiet1Csa0AR0ZBfKYo74QnB9To/H0dQcLRogcdtCMmUeW3F2/iK5sS+9thjjAXmesmf7EJy7If8vzFBV3YkCOmeVMArOdH31od3/WHuK2TYpbUM3qa2HWyDV
#z1R1aRZfz9elkM9dJ43Sewe5ivKEjpIrjDyZLTeaFr09SIJQg9WYC5K1bVbJrZylDrZCekyeu4Y4ID3mlwTzBnLNburtNi69I6oRZJ2hyyFZfSF4BlkPuun0ja/dbmVPPxoI2vR8klNPp7kEZAQ6J5G+f6/wqaLGSnvNDYmEvfTTdrtxrJ65SoXPC/a2htJcVZL3Wc1zWSn5TkPfX5TI6z15cb5UkeYhaTkHbAapfL/0ydHwpvwneyLyRfmNEzqGPOohDlMNx8KdYk+fVXeuq3y4Td+OhnEYMi76HCPBuOnxdkXinF/dc5L+HUjXzty27IGzxjVVQTKUWtX9dVa3ekftNz67
#HJYxu5bH9/brXMwV3FcVabvs+FU+1xri6peyWm3D8pWpEML4ZxPyvfHtPv7ASfAveLjittKxy+2W0Pgh5io3QsfJJaq3jelFv2aUM2odR/+t06d3/wBQSwMEFAAAAAgAAACcXcSh12ZXAgAAnAYAABcAAABTY2hlbWFzL0J1YmJsZUhpbnQueGFtbJVUW2+bMBR+369AlvpGueQhSSOIFMLSTlq7KIlaaW8unIAVYyNjFrpq/30GAoGFSIuFAPl85/6d4zwKEmpFQlnmoljKdGaaWRBDgjMjIYHgGd9LI+CJeSRsX5gjyxqbBU6omQrIgEksCWfoi1adys6suM1So/yCE3CR
#l7+/U1hjBq1gy3Ca7bgPv0gAa1IAVbHuRA5oXiGcMgdjw48+7AkjZUDZ/KSrpD2B9gQkiqWLFrnkyLwJ5piDjs4xaI3cRRZqLT9jERHmItvS62eKGreOx0UIopd6fXVW1zQPB4dI8JyFLvr0PxhW5dxAxnMRgLbEIvSiJadc/OkpVWY8kWfxgJaXS8lZjbmmu4tJcGCQqWLbXemSCwZig0OSK9G0K1rjMCQsqnKdlKlOUKfCtVnj634PgZx31Bxf8HQb45Afa6Hm0bz18ND1cD4/UhwQ+aFKbdjjYUht0odUqhqMhjE+Ecqh6qRCTKxhTFUh1R+qGtHjjHklJWcHhfQoDw69
#1pa3Fx7KSxfdfV+8PM5q2CuB4zLGLILsbhD+JnCaVnUu/y4gz7h4I2GV8/gyoxUXcJVNizRdNWRqE23S7E7BFdr3iPLEBfnN1YqgC0oilqht4aKlenfp3UyHpd8/6JbeibfaAcbPbyyE4h/Lp/TsXk+bkZ12Obfm9CNS89xbLpz0Y2hPJcnKYCzNHqnXWDH4ErYilN4wiqezlYIf4OZh7Glfm8kzCGSgKlNGWDaws94UQRWlKGivICQJek3Z8UsWdUs6PDvtYtPvbd3Wh4fnf2pl9pnVfP8CUEsDBBQAAAAIAAAAnF355n185gIAAEcJAAAlAAAAU2NoZW1hcy9JbXBvcnRF
#eHBvcnRDb25maWdXaW5kb3cueGFtbKVVXW/aMBR976/wLPVlgiZFbJoQqQR0dJX6gQprn93EgIXjG9mOEjr1v8+JExKaFFrVD4jY5x7fe+6Hh09MBJCgNORCeXitdTRwHOWvaUjUWch8CQqW+syH0EmYWKZOz3V/OikJuRNJqqjQRDMQ+AQVK2capJ/jqswXTHPq4dOb0d3V4DqMQOrfafZr/+fHpxX8iQV67eF+36325uyFLmACQhvvPPyHstVaV8e3JLVbHv7hnlf7D1QZw1sIzPV3YL/qF2U6zTWROo5uwM+j9vDEXEHlfSKobGK3PKcSNZoR55CohSRCRURS4W89vJBx
#DTEm/mYlIRZBdlLiav4vIApBGe+nhKua4XwNybVYELV5JrI8vTjJz4djkAGVqPDp3+VWEJMQEyTE0qfIRE34hMjA4nLYa2mcE1xJFlzsPndbZw+QXNIlEyzTQ+0jctQeAJXKj2IN2Pkw/PsnsG3UQ6fV2X3Mt27Xlp/JgUTdbku4qKTxsItROrgjoZEzNzI2+LC+JWynbiOgBU31mIO/2afOtnEDXVvHr80ointbpWnTouigphJz08mcPzKamJKqFDnH6JFKzXzCLcLE+sgUe2ac6W2RGDQjQcDEygjYcTu/Om6bDqbN/M2MCMp3QhTO5JvY9LBcMdN+PbfTbyF4R8yZhDDS
#R9XMVgZ6kiSKclezf0dNpsbDbPQYIfpHwTdM0LJge+4HuCUth0Ijy6Momq4mwEG+HiUqhcvEdzvG0Za+ypYtgDX1N8+QUoXMDEImcTRAgb2dcL5FRCMZC81C2iiSHVFbLgtem8y2znYqq7fVWi++tqodx1qbaTAFMIO5WbvFIKyqtnekay3Rm7nYcPivYEuQYT4jDK3KuuEdQQoHSzHuN3bjcOp2r5l9GG+pUmRFx5Deb04PWx4MbiZZSOR2riXV5p0OrCvtg+K9ACZE+JR/KQhL8ZVA5tQHEXwmlKFTy9nbIrPprnbLIbl/OnTsS39x8h9QSwMEFAAAAAgAAACcXevjr1IB
#JAAACUkBABcAAABTY2hlbWFzL01haW5XaW5kb3cueGFtbO09a3PbOJLf91fwNJWt2S1FFilZljPOVNmynfg2r7Wc5Ha+0RIss0KRKpJKrN3Nfz88SYAESICkbCWjzN0mktCNRqPRaHQ3GiefvWAefrMeln4Qv+zcJ8nqxcFBPLsHSzfuLb1ZFMbhXdKbhcuDb15w93Dg9Pujgwd36R+sIhCDIHETLww6f7HoH4zpxYMZrjx4fA98/2Vn5kfPA3cJ4pU7Ay+mmzgByx6hOO5NUZvf3DgGy1t/8/IDR81lBIG+hdGXDO+Nl/jgZefZm9N3r17gD2dudLpavYMtn2XN3nrBZ2+e
#3L/sjEf9Dvr4GniL++RlZ3TYz5pdg9j7N3gbziHKiRuQjx0r/X0auKv4JjwHX70Z+OA9AB8y9yZagwwFGcY0caNkvXoTzjDhEBscA4imswiAoNh4g8bwLgw4PKe+D7lxE7kB5FIEgtnmZefS9WOuyZk7+7KIwnUwf9n5z/kGctSbQZLDdTQDFuTBWRjNQTQJ/TD6nkFdhhEog7pcUIjfMcgJnrMXhNLJfRQuQY//8HuKWNKSMpQQcnPvzb4EIIYsO8zIkf2ZuCvENTZFA6eieRgFILp2594a4h6XN37lQ9HCgsTR0y+H+RiDUxCFlKyzdZKEaFWR6TigfDrQYtQJ+arHOB5z
#/Puf58+taRgl1iz018vAugcuZJt1H36F/xsjIbGeP+faY7mxHl78A0DZQICvMcBZEuBfOtaNGy1AcrNZQemCEjn78sENgN/5XRjsyRQkUDStD1G4AlECUb2Hy9JLNh3rk+uvIajd67NRqoEyYUzhMuFNivCIwt5N5C0WIIp/L7D/hP7E9XAVvw3XMXgPucF1AddeEVpvXP3e0WGeMDKVtPMczQcqoukvuam8AQ/JmR/Ovlhv3FvgW9OKGcStJDOX4qmcuGxpp2MsXeGVk3oZBskUq0AmCoNqoLeQdi/IuNxF/znVcGickLfLpRcsUujJvRu5M9jwwve9VezFPJ6U7yLjCbuJ
#0qFcvwsjqCaWt+FZ+GD56Pe4aiYIvGQ+yA+Vk8FrpXQ4w2o2fHDnc54DIx3e5Xj+fNh97nTh/25h4ebhX4eR928oJ65/6nuLYImAGKJpEoFkdq8xZxM3AYsw2lgzN5pbt2TuqnQeA5pAmKbTRZqdRev4vnTxCJtqNXPFnS9bR9WgdeVHMp+FcWCGaWuBvETao6496ML/1aBGqgzskYlE0G0wgepBWyLITphpztoKNUg+YyskE2mw9M5Cf15HeY6rgd54AXgt9uhoLGINNquIrL1laM6bNwsDw3m7giBNpuwSku9vSgeEusia1tkKdaal5my2vo9LxGOsJR6f4F/eTKbayYHG
#TB78leV7wRfrFlvQB9mKLtuMM9HwV5CfX4j5LVP0+IdqRd9wv5NtFDUQFPcEDcHIa2JzzQBVN9IMGmacydSrxHi2jt1bP1szwolJDXgV37i30yRcmQJO1lEcZqeD126gpachmZ+8eO0y65utuYcX79a+r6UcqhcsEU/9XfcGLFc+lH3J8YY27uGuFKefCdRXUegzLNUrRYCmxjPvYeBl3OIWgfQX4Wyt7ielFIJSRw/sVWJRpkJnFcRSJY9CHweELAWvDnLMkh0J1Sxnv+3ACVdfDl8jp4JcFMmYpEdgJd1o8mIw3zbVtBtjujWO7pq7DzJEGp7R81ahhhXdyA6V2oYFx8d2
#NoB0YuspsTMvQPuddQ3gsvS+gikWBige4hfWaTADcRJGeDKIqHzvWB9c5PDliJAKjMnCVpg4ePbDB87XEAM3mt3LrJqC1IQP1a4EqFuT6qOpgZGe+abilGaIwbo6Z85HL7Dc1Sq2ErSBl5hnyJaet7AqtCzeK8XSb8OZJMfTggGs4jUKUdTgNgJrzO8tDescxLPIw17yGiND0I1H9hQTL8eQ07tjfOjq65yYCOe+oYBVjPma3APERcrEKPwWW9C0ZSfsX5GWnLlQ/1n/tVBcDf4152biv5Y3/5vI+leRN38DgkVyz/H/BmE/DxPYPw6WdX63RycHWVMteCSeGYLTdRIao0By
#wNHwd2MEWE1QcGdki/Air6/BLFzC6Z3jOJ2VcZIIdQwFB8yt240186IZPKh2rbnnLsNgDv+FpiCJPDdYlJ9gIVliN1esF1mc5t5d5U2nomyRwTHROtbw0orWgw5EiV/3DbjTOOg2X0LXkGPwMIHOF3AZLGtaERge2fUpIutfEhcsbtuGOYBOE64XpA5stIKBC82BOdnRXN/fPJ9FAFI0F5d1uRBh2b6m8WJRapCAVwpNwRBErgAdhQRRLJDlDccDVtwaufN8H+n5MMqLf+h7ZKvGVgsbA8NzOkO2G/69Y+G/XnZ+6fdHRzORmgo0V4ErQzTuo/8QInEUcNgeXeZ3AMxv4dmW
#EY9mCB68Iqw8vWC1TrTGk2G8iKIwytExGzq39kxnQBme6XoGLdk4h8kZu0fDw+KIkBURqRTYgeWDBfzeZIIKmmrq3uXZO5ycXh5qzVMB23u8H7l+DuPl5cTuH9XC+DGIixReDoeDwajILpweYp25ET1NVkZkWT4J9Zc8hbexdVdwA++juOkMNdzHuV1noBHJfDT/va0x4l3zwf2HoWIH4+zH71LXWy43Blug3b1HTuGRO3cTl3m3KIchzxmvr+i+1c27I0q9ESTf5/v3nCu7Td8YU1MfgzvkygZzlTYgvOFGaewlE3mZOsn8MAYlShKKKaTqfQBpn6JMviLpzGezAz5Unfg5
#IxsPvMKVWn9eS/Q6mZRH9NEac6XSVfvYfKkt3XhYt6VWQH0B/+l3nP1es5OaSysKJO/mZ1ZdmmGmx2aMUfyKuSDAQ/IWBGv1KYdXDhxAnTNNwwyznUu+yydaaMToXrvxOfwwvXehvSdKqoGv7f3dXQyyE9NzW+PIxJRiHdgt7jdqkRJQ0E2HOKfg5DhVO4bpLlWKjf0REhqK6LJfjfBxO6MCZ9pCE6+4uw71gKg0S4igv+TtEtkfyvfexd0dmCXV7TFMtiIImHXmr1Pq4VRbNCcfJeM7hx2LtD0HKxS5LSw6aRcHhnSdZDch4JHuKgHL+HUYJ/KlquptZ4wNhf5Hiw4NTU/5
#s9aPf8GgqXssr6fH3e14pbaoJhXMF+BbV3kSw70Sxlj1NFY7OMSnsaJRsx6Jmp6DOy/wkGtYYnRLgfNwFr0o6Gipn1IUf9dTYHXJL56dOEz0LIYbsLQZkletNSb+j/rQZYyq7HCnw6vyEduFEZN88qcdM7NsxiQpv3qLKZd6jS0op25KjqECmOzk9RqqSh+pS73Tl4Cv3sGB3tJCKlHjeJpxRXmirByjwemy3fFNgQ9NlqqDpsEQC+ZFxdRvzxwhH4qXXckPdD97eIGyRVBg2gvoNa2cIV51BhQXdmFXs3MN8jeFc+BV96mZWSNAseXNe7okGxfZpK6RcVui4k+EBhZ3A1rm
#LJA3Luw6dIfJ9y22Ickw6LY2ZaMYMSb9QWnF2S7pzBEInA7CNj1oxUu1PGl06aECAELGOEnaf9lB0bnPFx2LEYt3MPZhunIhjx2U1AkN994fV8EcPKAgHmzzyYu9W8/3yK0533dXeDUj5ZXcgDjBv/vKWwSqUV0TK7FiWLTVDzSuG3SvggnLodSniptUDOndNDekxxvBWZgk4bJqEKyV0TjsR54JYemMsyGNS1dR3Sn7PM3LYX6w9jYHK64ojdFSgLrDvZh+frLhEulrbXp1hTk3ZIk4b3vILU6y7qBzYt3WoIsb5GQdQ4K4RKLCFomoEEWO8YiFGGQuhJw9lEYjOHtS2zjJ
#GzmlKR8VJ+xaJ+v6x2ElJEojLo/wmRJ6kqWv5w/NOgc8BF1ddajkj/p8qdV/5i3Hh0oN742FKv+QFCgdJ3vKnl4uNq6EUFxvkSTtq1FsIaKmplXzWCwAPnmGULu8M8ocUnatzihSg5jOQCFHQ95IW2y5piWNuFBB3tH0PvJYWTI+flcZvCKZp0zT/yO8886SoGNJikfld6argPxAHRT8ckaRE1JETJp/cpvln1g3ITzte6u88pquV6swSiYoKz2MnnUspHKXeHhUpDwQ9wjR5ZAac5npXp4PtOoD1qx//eXh4uzQ+a1mxgeZYTJmswlBywgu5bjupFD/IxnBkT34raV5YnTh
#djrTkwOoYlaODSgo0Q4L+v22WMAEjmSRxyYymoLohDlx9z0ueq0dBchyLnjPVkUAvAyPrEycFg4hge0/Dy8Iq9OwYG8KoCGd3kCCrb7nbiGx3w23IdJ5xcWTYTFIVw9vSVTOAGFZ5E4LTVl0rwkjhU7oEYEdpmyNE4HgKFWXrpSfyiSlu4xprvYu66FpNk/yDD0NKD3DNwNouHBP0qA90x5XS7yzhsGdt8DamISzmHbD7bkmOhoxD4N0bOKtdDSjlNYe2rVrzElmAqQbPhgPxnSvILc69G5+8JvLqKNf3tRQsE8Oag45A2wiChcPlaLAN9EVBR5ml0ThaAj2okBgCqJwjY+O
#AKn/9UohC0IbXWEQgHZJGsb2bC8NBCa1JyyTE3pBhtAX5/DIv0wLfUuESGigK0Q5oB2QnqPBaC89BEYqB9cA7QFn64VckdAf9ZVICvD0c39xdrE3KSiMdO7fhItYNu3oe90ZJ22ffrLv+qmvYT/Zssk+vQ3XiWy28Q+6000bP/18XxwP94o9d+7Uypc3dHDVc6SSO8FtuBDHZ2e/KZ2G3NVjtccQNzLxF1KA0ohjFhtQ5dbJY6vy/E3WuhhzRi5ExhDrm5fcWzfurSQ5Kxd5trPIMwWW1IhJASsT03BLzXyzivaqYK5OmhpuB8dPHUtipL2iWql4TTVL28vy1OG/M7dt1ouM
#admvVa4eWWDUva3K+K/r6zT0aZb6LqvJFFBRDyXhYJrOWeaknAKoGedutMnVxtW6V5xNm93v2sKMmjrb+YRyRQJ5+7eSBTIqc7oLRJvndwsoZHnQLB3ZNBFaQEwFl8iRKAtmidLl9ZJ16SiNh3++95LKK18CVr0scwFEi9OPF/KvadIYjtw0Eb0Utso80VN55WEApbsfDlxL1fM7AtKaaRG4kjBCS1tDltmWFdhLE9xUe7PWeGUDKUIgK+U1eu0LQhbsEsYbfBoRjx4IBv5CvnyW2Sv0e+UF/xkkzf/kgW+QC0z1ki+h6can+WFLg1Pd0kbnHq5RLzONuHlK80B4ItnmgV/V
#Mt4iUAprhWjj14zCRfjC+gr1BapKiapDxl0r9gK4lj9/uLRmbhCEieWH7tyafnqFavJBo7Z6kd7cAwT71Y0tL7ZQ+ubcSkJcaXQFxwO/Qh/cBH2zsaAhZc3wUMD8N9woTtwottAFnTs//GZ5SU869cJw0Jzdhg/pDbujfpYdij+kWzjOahuMypmqY96QEdIOh4dZf/DfmqoMTQJ9TpFwpmqcKSQqQG2h5ChoUQ66tvXaPrZOna5j9eF/tuXY3YH1SfzOPu46sOFA+K4L23wSvkLY/rDeOiOEdejwPw2HRaxDB2N1RkL3wyJejBAiHnSdoYRciOCT2Bukdzgs0AvbfBI7wwgJ
#xQhzgeQiZkgzwlyguYib4PzDxOxDM9NDacWGWy560MWNXkXQCoUySGoTvnVXK2iHklcjT2/j0F9Dq8LCT0B+CD0ksJCrHesimNOPA8ihYZ3MCtYxehvDIuUeqG1MKh8OnMnh5WWt5Ao56t7hIVeh82h8ennaHnabL/55eHxeKEpbifZAMh8mNo2hGBAAA7UxxUqyjr64tK239rA3sMdja9Drj8ZHE/jxeHB0aNn93mjkwL8Pe2P82e4dos/OoDcc2I5lOz17bDunNgIbW/QvulRYG4J6kuJguNnf2feYBAonxUn7Y20mjJ4UB6OX4ibDYailKFkTgnmSYmCY2d/se0oBAZMT
#KfDyD6iHes54ABuNe/3B4GgCPx8h4uAgRn3EzKPe4Bh9HvYc1MXA6R3DvtDnI3vknPZ7Rwic/UWoZm0I7kmKg+Fmf2ffYxoonBQn7Y+1mTB6UhyMXoqbjofhluJM2xDckxQHw83+zr7HNFA4OZ0iP/94C+dm6JBBjiESPIfo43FvPEQT2B9ApvZ7WBT7Rw7+MBweHZ5SOPYXmz3Sxu4NMDIKD+WASMER/nBsW6zbARQ2Fbbj3iFGRppMjnsDh4GPIZcZ3sPesXOU9inFxJoQ0icUGo2KICWjpf1RTsgHKHLLfC/LVco29c67SeQ9ZOWxyeeXnef9Hrm1jv9x6MD/Mzs0NqOt
#1W2a34/hDHX7/I6MhmdvY0e+vDy/HNRLd6zaMy8vTyf9QhHbSrSPvGdiIAxjUjgohcTGNzzmJCi9PCYnD1wjiJS1tqBx7+PxWLhKwW/WL2eTo4t+34qw0MWowS9jqCzgV7r7cNp5oXqRUJ4IeZy5akaDbGYICUJxo6H0pWFlzwfGHNO1TU4OyJmoyqlCz2rlzapPr+SqXOXJMB/e4xwENOE9i9oN++TTZ3qSS19C0o/lNalDkqP1c0TM/5cd9C8TGrIROf0K70F2Lh5CZTwc6xx9r9dBgZnT9W2idx+Avx5TEfejicll9BsWdZDVcchXHyqPLAjlB7lIATyIOZCdXsBu9fcL
#XofKu3F41FXRvwKAWsI/xiD65xrENMtKFeiUv2yrf+ctff6aebBQv8QRDTvGv+ZZMdIImbIRpJgyCHIbMh+UhdrTDzcIhHstaLKOUKgOfWuSWnDCV1PJosYiZe+LPViZC16v7lvNTt/D/SoiXW6ng+kmXkVgpY0e+dYJbs32Es9nOijq91RcrM6LkknIpHA/7CN9nCN7KeMtVAzuArALY1SdkrVzBbWQN6vQxcoa3nyCiJ2NY4DHMezItL7J5PLv0svIIm/Ccc+Z6xRnrNUDulzfoB/cl16FNiVo3aptUoSNyrAZY626k16KtHbNNyk29Xqhc/3Bd2fgHtpIaDPO33eX7UcI
#lgN6ZmLXcFbvkbCYBvnFZJeFznXLUZhxidv/Uj3GMarInYpVdIUeC6LLJ1VF2ptmgc2NxlasZmDz92mPjs4apssNS+eLr3M37PZri0yds3JFzTw5jEnOhTmEmCGmudum2f3Z7mnj19oNr/vlq5coe/wYeMgng5PHiNTEuBzVdfiN2N2a5xI86SZ7fC5dEK0IqAjdtZ+gQApOHMzMdMc54qo9Cbk/2JHD2xqjbsmq/RB5yzTfiC1breUqEmec/8rZUarKASVrq7WbEIfNE2Y1NACW2O7zylKXWoSrpyB/sii2SS8xKRwGJWPhBn1UOCKaO91Mz4sESifxVoCQrCrs96y5nka0
#uoxyPeUy+IxWFCmmNAUJvsX2Y66o4/7do+ypW1pR+SmQrSixzZ9pRZ0ccLujjmdVlySdKvLV6eV8HpQij4vcIpBnbKHHI6/BMvzq+qaJW/gZRgzJpW8pyDwPK1nCDqxp0x76F63xl2omB1mVjsbrdSaCoVgb3AA597PM4Zy6cIftXiWpJCxz5ea0SbawDuHCcozscLlro5pYJE+Xno/SEmmpFa1gC7mzUMP9mgI3OUK3drJvx/GgxFJ8qLImMZDTD/TDQD9w2MxXYexlVO7luYO5iTsxXCx8kDONcMZ/EtP782mZZeFWQe5kQb6ptG3givrn2pt9IR7mvDvccJvjadctxSdh
#byHNmEPbrHqOYVa/6spHXcfHY+bAV4xe5w0rOuqSZ6yaEqDx3FX9LoqP6Go/klGNnJR0TVG/dgNl9ro58oalojikTctFYVSl166ar02hr1xxWenNLI1XHrXexqrz7lUxtNvKe1Xa89DG65NNjzNS4owdlHIsrRThIqiar4B6xbhS6LqFWwuIGj+/qU9yC9ukwUMopbSYX18roGjxAZXSftpgm9Y7nlrUbIlxk3sw+7KDjNsNeTOvEqzAYOpaamp065xn2nFAXjR36es6IG0cWWnP/ygek57lI8Wae+2o3l4rCZnTA+FpFKHnWzkO988bcrhfOppcdjSUFzK43mEX/n/dw1lW
#CLtRZriA8zqEcgyyLHEZ53AbXE/sFL0QgU7qtXMkWhyDVrlvOWA9PzOvQurHbyY+wO8KpMl12F2Rc9LD33G7tFHmozcM2/B+kHYcISJhP2SM5+LIthsqAPn7REV1NmhfxeYnoJ6W3dEADYb4EK7Wq7wuwl/CgyTKrUHDIudr7qmGCx9/j4EyV+B3DiR7fgYOZBO/X4GAlSc69f3wW5yVmJlt2C/iU9wok6Je7p5BcnPrudUj7gCOSnXrP81dMqJatz9SHNt/RrrQpemz0gUEksxZJpwkb5YPx5v4s4Ve8AmCz2ojfdA0CDj7cSefQQy/LDTCKdE39xFA6QJJWoeruNMUIPmA
#sG6YKcsUG+ptI4Ve8171ujaGgn1v3Bhlis/VvGMtDBnHwB6Raxml9Z2p+aw0rBZME9Lq9V1cRf8bk5N9upJqLe86uxOBNE8bxLtRnaxBHQjN2x95QX8f+JurIIYmlA/maEkVs19tmRwLcBjrbfiQiXPq02DZugYCXmKMlDyWp7MSpEQbXTRRGlgK1A1uCZwcsMnSTeLMefjxgcGNZvfM1S/MKrqn6Hurm/AMzUls7HTaX2DgQfcXGLZzgSGVYe2rCzKIn/LeAre8H+u+QtplW3aX1n0Fp+m5e2v3FX7SCwu6rXWo1zNkNDIhNbrSrmArQBlWs9WA1dGoiiq3ZSDl+GguZ2y9
#8eKk+qZ98YFatg5QbiVKsLTZ8+RXMTxHR2COVtN0Fq70A1T1ZgRD1udsBQq9iTWfHQyGHwfGSoymymomQFJLR1nGuKjGUa1C0kVrDqAu+q9QYXeIaw3oOibEVM6h0x11nUFXp1CBgKGpRaE0dvLX6SFbMCvPwwSC4EbmNWZNO0N7Ztabla2uV3C6V3hnT9ttnRh0+/7xhn41r9VXcztTWrsTrx/0bxxP0X3aNX10HKemlZkWihoO0zBKSN+w33pHI+U5lFMMtO5CVcr6Vl8/KFr0aPA4RIilWwiwXjS08+yWvAxMfR0ifdgVC/gMthCpLYnSFoKtXDi1tchorahozcCOchly
#VUCKq9FpYzXyhr5wm+1plic34B1epRyV+8UqMutPvFjR3M6Ly3Tw42+aeGQ7vB4xffuVKLLpp16Juj4iA79N6iuY0feE6h1SbeNDZ+7xFuxxG8qTEerUdevjI6xuAU9Dn7/BgwPU49sgzUlw8tKsHZYvwNIwaBVAs3NU+W1hJVwutPQmdBHHkQxdBXPIB/SyuXJ29WeS0xhjVUWx+kyteamjUR6Wyg9POThdeUGQxq1yyVbjdnPAaJfphD0r7mdPVk2zMIq6aWNGju42Fav05bZCI1oNPlnH1lVwF1p/JcVirTdgAbciY7etLbpttV2yNR0pzSOTjaOQ9T1Bqugi1a5kVlSx
#xToJOjZZxYelaQsStUPzDXWYId8xMCFEogy8WlIir5E2KKMynxCs/ZyKWk1hwrOCC+Z1dFEmoHFZkmJis7AZ6co3WuDXYBYul8i0nFu/xu4d+Jv+2w86qc4CqbjOVTE/h3CRo6TGQ+4nF77vwT2XrdHjLDUc/hPV/pbPSdorpn0KGWBwemC1u0ysmgpZ4rjQQKJKaK8lKeYHASRbpK6G61u/zkka5JPJFqOkjmB9CP3NAip/XHYfBZnQIdA67sK/LfTvY6uP/o2cARFIZlD2kLR1mgkiI/hphZFR8cNL4rswETXdOtiCrlNJH+y9oXLLy2AfSh2Tw+N2Je8j5szTyp3IsB9V
#+kyKa5Vb92W/nxyUlKuqrKh18w24X2LTYloE6kkKaVWncDNRqGB5CyW3KBt2q9wWIeoRS22V0ajn3tuX4dqX4Sr+Md6X86fh5tfY5WW4yArbXjEugn9fj2tfj2tfj8sQ+b4e174e174eF0fcvh5XAXpfj2sXy0rt63FpoNjX4zIH39fj4rH+XPW4Cielpy/JJRwO94W5lDhLkt5qLvR96S1Sesv3iQzK6m6RX1oqvZXzdPBOkNpej33xracsviWfg5+9/pagso2qcOU9gftaXPtaXLTLNmtxPULVLW7LyJWP4mWcNtYrICUBrFNCSv0sHkLMRqX9ipd0OFsqxaXHVLOyXDLI
#HWPrj129SzGnHyLvqzvb6E0pbWw+o6yX3ZpQStWWC9idXukx9/TKnK8Q926x9PSqBW7+IBXhNJOt81IxvQ+/TdYRtI8SfwPnxfeYRmVNiwnDXCk3IhNPXsmNUHwOEhTHJYMwyvxiY+1R6W7lGqGEqGx9SLI8uPD/0DHLKTioPwB94p+2dh0maF+9TrevffW6Wki3Xb2Ok2Lt+nU01+xPUcJOWOWPVcSOZ/C+jl1RXvZl7KRtHq+MnXDPWHSo8T91yu8gY8XIeQ+fO7TqCZ8AbPd1ntJNCc9Rg74SQlHkuttTJ4y2k+f5yFjUe5H+jQxaec5+YdHV7vr+xlrBMwZKMKm+XZoi
#K0kATeMi+Kt+7k463lIOif/cmG5na3TbebrtNukebI1uJ0+3o13pXFOpaVcDIDcbwpV1586BtYjcuadTOIJZwSpLQrah4WsKLPJlC/m+z22n3SsLHI09ugu+dWPNCOXJGy+AZsQrygzs70eRiSjBd4qwWHWsi2CeftQtTYGxM7zTBLIdj+Zl5wxahF/ghk1jGWbnRh2EvcPGKLMgTJIh1g5cnRxIuKoj76azqHmtH8k9OaQ9guiz8BaTfieX7f6nln2pXLW+An5EQd3eXbZzsPLDDRJOCyWwQbvR+GIbQcFdbEv3tAw5ww1bPeK9tyo7vPltNjr23brNRojakdtspgerRier
#n6BAePUAhSrSGiTql7Vq+UiZUVzzCJkiqFViPMXQvNT47qKqI0UCPC0VB881k3s3WACo/kPtgw3GIK1t3naCjFmZsSzLboRuuOZzrEb1U+RaSxsjShpz/iZkG4iiNOYEnjYXYbQhG2yKr1a8XuLF/hiDLHVNUg+WJ1jVtm69gYEqdpbpIDhjg8cuL2a8fqxrsAy/ur6FH1BouIA4dwYuNYExY8RTwvj9AuOBKxYYz7/HXGiTcHkb5h704WnBv+dZN9IIcEhH1uy+c4FobOcrCD/1faQGii9OygmjrXECClEdaapB7WwYDSppGgTqW49QDqBBno4GZSQ9Vp+wrP0zVc3MWjEd
#Rmsrm0iOZuU2om7HCcp2tpLR7u8kJuU8UsDC/uHs2P6ACo0NdniToFxvsDk0SVVuKyPwGiy8OIk2aJrWqyzfSxVkvwRuso4Ae8uSxdkL6WBSFUVYJnb5THvvkkM3zubbjVmIE6i9sFf0keYg69B8BnjYR82mRH92Zb7cKLl4gFyJoEKsO2UVM8R1UWeSBPBHznrdpULNZtXNa8Y0MegPENfk6DSP72DgrcZ4cA9txzi1kZrFOZVom8U6Mdp6YSQCWmd2Dd+JqBX7xNA/QvyTI/SHWiPNY6FK1HXjoRjhbgqzfm3+a/AVbh7WX6nPm/rTqmP9+Qwe5qeTXnOgpWVbDuSL99bJ
#QKjPHl//4TsTxKdwuOvnX2sqrb6Urc9hl7waq2m+CCTqeqToOHvmZZNKi3vVKuslcXNA8f+CvpX5xnPjNXlMKleVTxFJbvP9jRyzmhR72XpNJ1Zbh0xofiLMahC2UminQYGdbRdyap9Xjas51eRWoYJaDRmtWYWNlUcw0EL6FRXymjzLksF7Etbl6luU3rJQU4S76t7naooM+Yp+8PzRr9Dz+nEHf2Oq1B+rxoiiVlPDF/RIjozZeyPNK7vL2F12P4TbbsYqesUnUrWrNJjWcNdZCrqJQc0z36Q/Ub2gyoujp6J37ldvgWWVKkO5a17ybBNbhYejDlcCFCGFOPHFChUajQef
#jO9W1L5eV+/iQ63uzG7r5bUo3KW+etDoKD5a2k8fd7AdvuTSyLh4kzz2Vq044Ywj47xMW25VQ8q1onPW8LpaLu4/7pbWWatKh5MrwZR1mppvmA8zlQb8qnVQuS6Tg5Tc9qjzOFdZPqy4Bt4hFiL5N5V3qVmhI9aoxyojYOubv1p0CHlbER1l52Rtnba3ttLnzOuvLd0c3BJRL8eh2qblmyuUpwU6VFjpU5VwW7XIWMDc8oI5WKFyhKiIhXy/1RGpVl8DTZ9Ky/YbMoZ0CHaHe0FCGgYgl3bxk0K/jPvov0L9FSizDHGWKKGM+FQT5bRM1HQTQ5OK3A5tQNagZbKKFw2kxJnL
#sNSxiGX4bTh3ofB9BZHvbqw7VHYJEuIuwFn4AIpW4sk1mCUuqteZcgVjoAg6ylgoMyqnKxdvIap2Ka/IHzVChRGjak7uWfwBpw48oCmCqFVNSarI/0GNVdHkX2VNmAQ8FxzT/ORkPuGTg89QWYTffv/L/wNQSwMEFAAAAAgAAACcXRV8rM71AwAA6Q8AABcAAABTY2hlbWFzL01lc3NhZ2VCb3gueGFtbK1XyW7bMBC95ytUAb0UjiW7SREEdgDLadoC2RAbzZmVaJswRQokBdst8u8dUru11W15yEK+Gc7yZjiavBIW8J21DymTU3ujVHTtONLf4BDJYUh8wSVfqaHPQ2dH
#2GrvjF33k7NHIXUigSVmCinCmX1mpctout6fpqsQXxJF8dR+fz97/HJt/vGQmEXRIwrx+wL2SgK1mdoXF26xtyA/8ZLPOVNg1dT+isl6o4rjB7RPtqb2pTsq9l+wBMEHHsC1jzz5r3yRjs9CIaHi6J77xtupPYcrsHjaMSzq2AM1qlhJzYxSvpNLgZiMkMDMP0ztpYhLCA/527XgMQv0SYYr2b/kUcglWH+HqCwJLjZ8940tkdz+QCI7vTkz5xOPiwALK/nliVhC0H7dHhiCdICrPBY+tiC8CWDOKRdvtpXrNoaZo+WG+FuGJZBkdASYcwFheEEBieH0yq5Kl9yqXTxHIvDW
#6a0VsQck1gTiPL4EV7LN1Jvh59UK++qmIjC5FTxabBAkIDm2jNqp7VGw4Mji4/UUIZ8oSIk7HF32YD0a576O3R5wYtAtjjRZ+8C3RIDdhl6u7ZTcdlr8LhBfBAnymLn2UWj06fBF27EijOgb5E3NkkkFYGWlMosVLxvTA/9wArZJ9cRpNLaKeXd+nvQJYJewzs8b3LUyNSbs+2vdPqCu0n5iW2mR1hgJbQDRDGZAb3aDQ0u8Vx7l/raqWm/bXTnWgP7m1rD67dWqU4MbY9oUxAeoZ7SGOkx6Zm8oofLzwnQHo/FgNBgfsy2XG0IBxiHrJJ0BH+Oy5t5GvU6hZgI6bQbVoTou
#33xQeBwMc1pPvMb25r10vSZkF/QOcnEHOaaH5k6t7yswb7269KsI6broAQrc2qXh0rvGJn20vmOhiI/ojJI1C80bnDyTnVIZoS4GwCj40X0FkeQHoaZXg0UURRIHOuPNecz4rfPTnM8FDCWUfid4B69kJUvA9cyhBASlWr7esLM8VHx0odM8oyAgbF1vwvmNdQalVvaSSK+kgWR++WndrjmW1gYL/EfyrwJFkTFS/9UrUpBo1E0ive4Jw1lAxt25THT/B97p9Xfc0yt/NYF/0NTc5v5R5smfdlcvVgr6yDNimNZbazqZFc113DIedE5QenTrjNFpk1+HitIACIU6cNsqNa+A
#0Sd4IZox1YlRR/5qcNX2juR1ksTThLOtuE55d4zASc/I30ud8AAZeEqdquejbi6f8MZY+UdSMoqk/cTj+6dt9xzSPYg8CxIicVgogRV89gWJ3c1TSbevLcRp9LUnLq2+zhHzMf0XfxcYOnDQ6nGn4tanrBagtMFU95KiLH8kFKjidOIk36Q3Z78BUEsDBBQAAAAIAAAAnF3sVlodxAoAAIJfAAAgAAAAU2NoZW1hcy9SZXN0b3JlQmFja3VwV2luZG93LnhhbWztHO9P47jy+/4VVU68D0+oLV3g0F5ZiZbrUT0WEO0tn01qWos0jpwUyq32f3+2YydO4sROWhZut16Jhdgz
#Ho/nl8eT9O+QP8PPrfXS88NTZxFFwadOJ3QXcAnC9hK5BIf4IWq7eNl5Rv7DutPrdo87a7D0OgGBIfQjECHsOx9aonFMn9b1cKXgUxR58NTZuzy7+uvTLQwjTGBMI+/ZS0feoVm0OHWOut302QT9A6d4iP2IEnbqXEA0X0Rp9xewjh9RsGMFjM5DAb/gGZ35Csd/qROx6ScRINEquMQuX/CpM6RTQHL97ENSHPvicVS+gubM8/BzOCXADwNAoO++nDpTslJGDID7OCd45c9Yjxyn0D/FwRKHlPoR8EIFcLLAz2N/CsLHe0Bk7+cPvL8fk9Smq8Ir4sLwcwLW53S21p/+Bykt
#gtnXAVveFHmQ9zqtKSBzGE1fArqiwSqK6GanKGI0MKKcaN0QHEASUVTpQpzWV+CtKOS38xcfUBmQZLQm0MX+DJCXGOdgPsQeJt+djgn5iBJpQn4WBCNrhANMZpAMyCpclGMUVPKh9RBPF8h99GEYJsgPzKA3YDZD/jwF6e0fdG1440dMB1K4QzPQcEVCTBKQC0A5awSawmXggQjmZEEZ3Ob4it18CFNRgj2JxSxkGeiYsRl9+SZRDai4U84pnd+dUkyyKSKgQ5X2WuNKdr0UXzLCAucQE2pmbsEMrSjCEzOAkB/N5KLnewV/WesLI3oTG3nK7QtM0D/0IfDOPDT3l9zCXsKH
#iEoOlQnkZjpi6+hQk0vmiFrL7j77V5D8zJSdmDElItPJyYxG8Drlkif78nLNbFx7StB8DkmoQSm6FMkfh3/64N6DqfmR9lZL9jaM4zkK+Yx6w1MxlY1lo7ayyqyVY7cxxLmFTOE6Mi+m3xFct9yPL3gVwusnmNow7ldfcUMu8FN9fm3JzzThENPiUJHY1+aPmO/9cYiagRKNFz3xg36nGDXFHcL1iAivQByNIYE3BGQWj+PDVFPb/4ugWWoU85EU623f4udz+IB8xAIxnU3KDGjJiPZsFWEtJ/TD/1tjbE3UuuH9jnZtxeW35DjGHhqbXoElE1gW/A8A1fBKzsthBb4nUzAL
#NPCw+5hFzR5XelU2wOpYomlmkhl2QbOWb3lGxTqQLGHo4RAOIt/JME9LktaL3/Jjks6N0xOHHo84fX08dpJt/9jTDy0ERCWkxXGoCEC1I6aYun8UyH2Qu82XX7IFTBaX/MQmzAyCYTvmmhaJRmRiZrfL4w4+6sdGtDqm5qLE7v4Ji7m2E+fJcK480nvdwM64B3KXFCNeGBIfd+ttjI03VM/qVWzY9lG2uLiKSDYzeOMoqjaPCuvK6J1FPJXMVh76pENsmJFx+NmOallSfEjsFf7z2/rPk8HgD6fFzt8jukzvRb+TYxolpWO+xwDswE5P6sXjvaAjb/wnLlUW7yuCz5TpqcE/
#SLUzHkGZ+xWF6B55iG0K98qloQfHnAlOet39w3364+DYyVGQMgLcC91NXJHwjSyXRntD80l1Aj3oRnA29mdwXeob1GZMk5UCWjoitSUH6TJDqjChPY7gkv0OkC9iP5PCZqwRxcQwmCx2Qd3SXU7UjeqSBwIW8pvUqYBNJE0lpoJYZqDLdCjubMCavmBCIlCxfDAG0R4WbAC6h+rjsn3hwlzEcgN86FVZfKsYPANRL2h+W1CbODwzPjV2xtgy1xjkHQFBwPWH/WYFppjEQyuASypScvk9O9JSx2vwuLbrzB0NFHEjeBlEe2xLKqK/XDi/wNQn3sI5CiN6oo58MxmqGzAOTnNy
#B4c8RDQbaXGCmbDbnpRT+isDY2oxPtGY5owVke7Daulb62ICnIeTBxYb1TIi0Z6dC9CdpgvI61yMwlbtZEtjk9HRyR+1QOuGMXVxx+rds1Nv2cqPHnWwSNnnks9+WG0llXv3kXuO7I5YKNv2l5DJqR/0jEe8ZBX5uDVjsrJGxyKroWuK7T5uBHwn7PgELtEAe8bwpcnazmHoEsRt1kYrLEl3VLTrALg8Fu+2fz+qDd3Qn6otlZweN/xWZiwVftPJrNqwl5xnMkO0npBfvX+B/qqmK7TYIMUVdneusAGSf5krPBkNd65QtJ0rrHQXidX5GX1hsridM3xrZ1gXmqdVWIqkIiuX
#yaAkMZ2aP5EPrbIncvDPkDupnQDJcGLMsllj/wHHrMjkRCxcfS3ebMifDcHr8onDNE8WsbaBTtdOGrHWIHEUz7XF5BFrGistNY7LW3X2iDUt4+09shIFM1Nob8u3s2Mf3471zZxQxYbdAeJTZuyZTZC1zWF3ck8IPhdMzoF6ndNS73rS9P/PZZR24D/WnhcLcnL1nMc298O/7um1kXpxyM3k5H2gaCJyHE4fRuQzADozPEIevAT30NszVIqxGI4PLC+9MpAmzTO7jl4FbGJeRFZB8kEpyVc4kvfgNoTzq1mFcJ0fzmnqiTGGKOX8gRXnhwQCSv6bMF/Mned/nnA9/wXw3z54
#AshjpclNtqAxd3tW3I3LBBozN5snObY87JaxW9Qs5LidX8hrcluJe6zcnsnPifK7jOhIa0d/zZTlmern8y6yZ47eteHeiDJqRWA4oWaBvWGXYfW/0/fUcbfb8hr188S5uP6JZSqpnMr9aJAObHTWiQG3fN6R1BRyi00Sx7U8C0tJhflqMclTtTNnwUfYXfEXRuR7Nq1xOAX3kwgH1W/eVFLA65FCizxeEQMHqi4GLkWgJM+vCZIvz546MhvOFscnueCvefICTEuV4/g7TSkUkE25U+RtfQb1z0EEGvI1n/H+Jmumz1FI8b2wp9lqy55jr1wW4dVxvW2qv1TNBtkjyAJvw2EW
#QwPptiar5RKQF+MLFWqrdWUr2vvIH22QANPnazZIQSV3OmILLNKGIu5J8/x0JR6CswkMAAEReys43ZuPW4mJeIaRqZ9+/fVipYTgQm7ssFlCLJliFzltHjmJvdkFTrJtL3AqMHcXQe0iqF0EVQ3zriKonOu9wn561NS636P3534zRBdc8PEv6IK3QML78uKZLd55ctm258m1DN558503f8feXKmaODn6+Zx7DVNrvagmKQ6FiSd2xemyNbO2m1lFjRRY7t3FSwCJh/xHvVG8Q4/okvbWLvAsu1Ya+x6r/JKzijulutiNX5ZIPhMSk7/nfNY/73cSUmxkNZG9TQtQq0pMt1h+
#mtZRZ97flU/tXt+Vo99NBepmZaTJenh9n6aWNBM58989k1//xWq5dvWpZa1w//ym2fGyJLVtZesQL+/xAK+LujNxqdnl3fa2u0l1bINPVMiW3Yo6nh/5okTtsGvxuUfZyr/RaKGLktPceiff0C25YuC8XxH24Y2/Q0j22Hdi5/xbovKRlf7XnvPM8xjyUE4o/zabCzmVUeAW0H3UChwzS6LgiI151estAy9ypNzjtf1xfBxyGDjLf3/Y0Bq97VP/Bctkttcr9aaHlqbl2ZahUWl3aQZRh7jfUb/1U/gIXL5o6aOhkmqEcQRJyZcJE7QV66tbB9us7rY+VHmFrn547i3jG4LY
#fekZr7MyvmNc5z3UnBZfgacr6hINqtrgYrhy28XyJhGBkbuAs3j1hrrFPI+YsanHGoOD1Rs4MQ377wdzKfmCaSmfCizSamz+U3fqqLRXfmD084f/A1BLAwQUAAAACAAAAJxdFByXeqwEAABKFAAAGwAAAFNjaGVtYXMvU2V0dGluZ3NXaW5kb3cueGFtbM1Y227bOBB971cIWmQfFoalONs0SOMAsVM3AZwLYrV9ZiRaJiyRAknVdov8+w6pu0zL8e5mt34IYnI4t3NmOObFN0IDtrLWcUTF0F5ImZw7jvAXOEaiHxOfM8Hmsu+z2FkROl87A9c9ddYojpyEY4GpRJIwar+z
#8o/WdL4+TFd13CMywkP7aHp1//l8hqUkNBR68ci2vpFALob2e9e1rRn5gT02ZlSCD0P7BpNwISs9T1iAwB0LQNk9y74pBSramURcpsmU+dr3oT0GFZg/rCjmlcwm0kcprpReRRFbCY8jKhLEMfU3Q9vjKSgeIX8ZcpbSQK0U+xLcXLDVLfWQWD4jPrQnKBLYvtQaL0aMB5hbuamf1xuKIEvgK0u5jy1wHkVjxINMTou95Gf1+c+cBNXXcqn/xFbXeE4oUdGJpoSWaghYWeqG9lUqme38l+IXzl5/dUTW+vwexZAjTYQRApQ6k1aIbaWs1OrhtRxFzF9a6r9dfNtvRJ3OrVg3
#jJMfwEcUXUUkpLHm5RTPpTns1toolRLSVUQ6jpjAI0ltq0jR0HbtrUDUx2j3SZeD9RVzSfzGjscSs568uk5O7RK0k4FZNGOktyD+kmIhlGvWrRgj6uMoLwnjuXHKBYMyuEE0MEt4jEFmkwKRAkmdjiPzEcWsWFfyI2eJChiLfpZFoxIDHbLk9z0cJxGSeFtCS6lmw8G9XMryEA+x9DYJWMo0GHRXNrJqr3eKn4WqEfQcIF5tE/hkSvKYcWhSTyggqVronfXcntthtfQboH/M+jX4YGRM1gSNlMm3DMVe2nAyb3dkzmmlzgCBsxeDAiVdbzsM6b0DgVFVD0nJyQMtvUIBsoGi
#FDd7elcatnRNGMctXVvt5CpJJuGYRYy/dCtXwfU9TsIQc0NfbwjnYjVXbsUdSwV++K5RLuJK8R76vDpHW3E16u6Ggd39QWprTu58F99ek4xcqoNtu/bb98Pvv60/nY1GH21rAkyeQJjRxozkrc9oJfOSHVDDytA+drdvgsyP1ioMKP7yEVEc1br/sW3dAa8JzCsDt/dnD/4cm0p/390G49jeu+2WztkUPePodfdb6Zir2lFvO07t1xdK5ozH+kIHIqSxmjhP2ocHu9pZ+4bUgajen1c4VH2Yjxk7g5thQCdAfJOdKSOrrjvrEQWqFUO+B9BZG86dqoW9t00j0UradOOYoH7g
#pBin4YYsk21fGtn44YP7d9hYj+dMxdPV7l9DpSxCkHWqUHZVo4nsnfBOFS4NfKfZXPPvA3wCCTk5HGDtzxsh7J7+EgjnIb4RxNeILxsIq4W3APhUt5eDAVbuvBW+Z78EvlmE/wzeC6fW3Q++k6aIhikK/59racziZzZi65KWba+0wAG0qaIxmasy0bb3iXPG1faeLMzSZ1mL/ysR5JlERE1lcK1GKBE4qMeuyqBnGD12oV38UqlGj8EejyaMAd12PFOUas3UKLf62UzQ+XJRA60pW/x4/aNzgD74VP5A8UrP2v1thr7jorXV9OhRrny4anJHHTlSv6XBGEojWbwvtXpaJxqP
#nMTQIGeSY+kvcNDolCZKmp4jtn7P1aWq3Qsney67fPcXUEsDBBQAAAAIAAAAnF3OuhLRABEAAG6aAAAZAAAAU2NoZW1hcy9TaGFyZWRTdHlsZXMueGFtbO0da2/bOPJ7fwXPBxx2D64dJ2mvl00CJE6yDbbdBrG3Ae7LQbFpm6gsGhLVJFvkv9+QeksUH5KctHtxH0gszpCcGc4MZ4bU4TUOaOjP8BmZMUI9x39A92vXC456K8Y2B8NhMFvhtRMM1mTm04Au2GBG18M74i3uh7s7O2+H987aHW58HGCPORxH7xWSfATWg3s7vL3jVwLZ4d9ev0ZTSl1GNgGaU+RRhoi3wj5h
#iK0wch1vGTpLjOhC/A545vSuj+5WZLZCN1cXKAxwgBhFGzL7ghaO6946/AfqsWCAXr8+jvqZsAcXo6njLzGbPmzwUY/3OiWb3nE6q8MJZgz76MqnG+yzh6Peh7j3HvrsuCEAfTt78ByYWUJddLLZJI0ee8O4s6HoLT/FD9SZE2+Jgg3xPOhiQX3kbDYw1a9AXeo/VIZ6f/Ab5iOIACcRnHjUK04D37NTl86+KCfCW6WT+Mff7y9Gb09+ScYrB7kACl7AXN0H5ewvZ9TLmj7qcU7Inxk9d9/pAHy89GnozZWDuFiOqUt9Te/vqU/+hBE47olLlt4aKJ9iHcMv2FfDX2Nvjv2p
#73gB8G/9ySdL4qUYdgZv+vDPCkXvOG4yEEiOD68pLDWcPkcn3tLluAErSFWhafxrvjcuHYMpDGuJ/eC4sFoP469zY7kMPpOA3LoZN6Z+iHvHlVWewA7OOY1OhD4Jqs1E01MMNJlwib6ljj8HMf7dWeOCHGdPJX3lJpO0qm8kGp7REOZw4pG1UFIoAxxE6ySb8U9/XJ67mPN9UGLEz4OfSqQfCNL/LNd5tZ8Ln645u0CnHfX23sIPZ6EvxgXfHuwcjEBA0DXeYIed4pXzlVA/EvKvReGrzHKoo8fhsER6CR+HZozM+H1PWNLq8Bqv6VecY22pPxWfufTKkL6SDi8n0kOZTEv0
#65UP7AcTdxoyJmSAq1C5Ro2bRi0lCjV6oNSmp2BhdFopQnNqpJgkWg7sG8NqqFPqgwif+mGw6mYYEcIpWNYvHg6CFOlIDXblzDnLM0VoaQNG+2qAcegH1E+bv3e8uRpgitcbF9ZySb0UVW1V6scwMB98ghhaLRQFyIhwKBMLYESC5hQcFm75s4ePPaRUKjm+yvBkT80QpfysRZa2eFRruzH1wQe5hgUeArJ9deNYKiSdxk8eVdqf8wLU9FXkfQJtJbY7NdroM/CdzKSPPgITCVe+ff5nVKdjQXsKUsiUZkkuykpLLlVdmOdzzwHLlumEC8cNpPa5hYI6I4HopKofFNjNFU8T
#9CY+X4Sde7XqHiQ2pZbcHylsJT59xb7WH2pB7/dgQ/0tEVuB24YOfNEFObHbAhXiLrZEByX2Nl7GBMNmZ27oZ6SNt+1plDpq7HI031jZeCKi6Ys38uKNvHgjL95IrRLbmlsCOq1OBdVjNlGWpQn8UK5Jaezb9FFUxP9unJQSPbbrrVhSxNhZeQ+mwneJ90XppaStGoeWzd11M89Ea2BtFVeLxWM+Nzvf25iJvzuMfMWIeMAijDifAuRj5hAPfcFxHM6ZQZso9gm0Eo2QEzIax0MDvHY8MEjVbEgsApcCuUoQ0mdPKghChcJKjOKnmQP47f7g99B1H/9yUlE71t9iVl/QWdhI
#6dWR8g8eBOfc71Jmodsl15injq9UPWCK3YdcY4ng5Z52FZA13n90Lc7vMVmusoTT2yffNciJWQD/1SeKdEuys0hyOlcn19P/Tn2gfc9it1H02/d6KCKMBCx6ILW4yiFdAvjMYdyIKIeVcVg6LJmP/wEvWPMRHw7lBO7Eq5esxI907rhoShgsOtVKFO1EsxZegMduihI+wWtySl3N9riaEtbu2L+jlHC0ocuCDWJfl+a0a1kyCW8ZkFXPlLhhK7YUwxt7T0jdTxtnRlhWP7Az0KT727KDE0UHKYvrrRwfz9Fa8CaqMEHBCrsuCnjTQMWhMdjlSAnJInzigdp0tdy1dhY4yyvA
#FEbDLxO7KwhkJC6lxbSrqaU4XyzwjFkayDMAB3YDhyNwJAYGM3G5GVPGkKJPLNNcmEdvTABO3TA1K6DbDCCi8Z3hDVvx+KUBxBnx8SyuMqi6cg2sR415kHtp3KgpZbzk+uzbS5Uoy9jAKoVlLV/HNSOettOeHSrDBoauoUmtBCDbmLTRW2HTdozJfkEpIGylEg20CteI3eUmOtGvO/1RnlBy4HJ6Asg72m2gmIWfUetpVLkSV71MmI/ZbIXnuqQUeM6w0/wECuXbhFd/ZrSq1s882iz+Pc1sVS5APHor+d23EN007tcBmWTpv78MoS69Bf3g3GK3pXp9Tue0sXqV+Pywis2X
#IieegP2BiWe975nMYHvrGoSE0oYSyny7P+A/ZMjUC8rMj5DD3pA5W5m6wVsI1iinWsCiidmI+AyqBmwug9RpvObVp6DGjnpMHlCsIhxMV+H6Vt0yam3WLms7iEXHBEJASSr7OR7NNKpoGiWKEu6ILusTRHY914iTBbI6kTNCoRLLJqQtILcuTiin+S2pm3asDrGZoWhO3GoC3ghKldUwQtAq82E2xPbrRpNv1g5BnknRgzWlbmreDEdno9bi5hodPDRSwnGz549FV1W0xLzVu9IVr0CISSV8N6brW3pK76OgHT8XxnOjPg2COKZXiePlR5RAXzK8frqgQBsXpbKVzHlgcgip
#16apd9uCb1ND6gK8XSaKY4oDC9oVZmx69JjMS+MMcXVXHcc/BkVvWhxl86tRTGaVctW8WdoqRpA2Nhhi8SOpvqt0l7Rp3ZlhPZ8gTW1NX9qiJNQnsxmM6QPPzmuHJbYrPG2pbZnkLk2C1/UpUC2ohA1JUMJuhWpS7pYCzM/faUFSrhpMk5+gJC6J4nSu62x4fYZl+lc8KylMA7dE6txNsAubOn2NSAFRrPQjHV0RvnxkOZ1uij85Q6px3GR95LS2bU4pZ0GSGesdSANHUUrT97BiXL5q2pO1mykbOsya+VY8PYXMPY1XmMyxdXYgQfS9noV4inyudYCw4h3uc5umiUJ/JF45
#bq3pZosOZTfO5NiloMTzCjC1rpn1fKcsEFJYPyvrJrFe4Lt52B3859Kb4/uj3q5SAUzpcuni+LBSMr/8lzaFWzYnQRq4s0hUN/KC+eRsAboMxis8+8Ijk98y1xVYcRnwPP4ZvfM+bbDX51U1+Gh6R2+chz66xq6omp0Ikh59K/6OkoHMr8Qe65FT2YVRCBw9UeutDYHmKGi8sZfdQJJjhGE0oYtgYYsgoTo4aD+fAu7SOkzs5PcjoXabodp5pgmezNX3fXpnu/mofDhecbvL+b92zn5pjS671cXs5pcu+uMGi0cyWiOTKudrYajaoq4/39UWc347+a7fngiZY6PxaNp2JL0Z
#J7sSp0W+IF0r5RtbmuMUeBUX7TQf7LDj0eYQNgmL6wIOtZD2e1Eluq0nIUQvkt1Wu51Wy7SEGFSz1EQKLqNc7BJ1Rjfzy52MUWpvIrLG2CUygVB7a1TeMHd9p5S4HWr0rnI71M5gtwUndXMcnDsB+DUXoSeY3F1HorNxeEtm0ANGUTeRO82/+BSyNlq10tPwKeZV6aUDIdbe4WWOqbMVZnonmDE+7TVf1hhftImBNnnRJY16etEl29ElbRd/C8fJJqxthceqQMQ6wmJeIWRUfgIEtAhSFVsr2lXyu2nQtPTAZkvJMyxsigMW55KS+J8FimTnPOJb5134awPcIs2ZfTqJCsRU
#lASjoiwX4QeYRQrIas8eo01wGqBPnrfpJsLJD1dVust3kTRTp7Ku6CbcFI/5iq+047tynRmO+HFKQbrXWojLgAeVZaMuRJ31pDlxXXoXZPU8s4d4t6YDrETCtZPkpEjNC4ea64EmzHmIp2o0qpSSkdOSi8nHLovgTV6R6EmUrJpPi0XAUY60ENliTWB2dOF6nv5JRSdhYQ99JF6c2KlwGmxX6Lji6SO/tem+9sQ3PEswJoe/M2Vk4oGVo94JNtNypuSjTCvlk8fmpRMp6kJYXZfLtESbi8DrmZ9+rC7/yn/Smqg3/f3+m/7INO8SDXYQHRq18AQq503zx0FBQPLnSXff9Ipn
#P42rnZNYn9X4DqOiys8E34H8ZbHnXXGKrYHbNna82AREmBvY8eST6IW07jNfaHMSMtoEaaY6pGiT67qsMmk5Eg6SJWHraHZfHtv44ICuWPSN9ekGm1rpGKAlTQ+5lgsyF9WiSK9+ICZuuUm8XVUDFj0Xtvy5CsiSYipRXZC7Q9O+0qlaRaEsI9MWz0Xzb1LAJZ/Ta53q/74nZX4f43PMKd/Xdm6l1vTU0VWQ6l66vKha31v1MpW3P3DxHz+3wS0aEums5qc2Yugf48SGdUle+YjHfl9TjldX2W55i073FXpVPhVgrY8FVjYPO9XynJa3/qoNddpkAFITrr0zvCAeMQx5HpZh
#khJD4doaOCi1CP6pVSzDJoOu1EjG/Ewy7DmcghXxaHZ3spJJ/nO7wxmaPW4ypLR4Ur1vLU6hCFPYlFblqlynY8AvvTClTavlYWKo0OmXXr7Ga+/8l551kVa+ymov+u0mZlB6+4G6bqhcotr0Luxs42uz4coqbMYuqXGTa4GvwQ90eNLsV0zXmPFX4pUpzLHyNzTNWLphUJrZSh/DJiO0LvSRCAl3b4Gwa+LBYioJC/63g7sVlucRlCy0Fu/lnl9yKmSXSJCySLvS1/YlSLcJjdoYbWcrCaGCJRi1VvnFzbu62l21O1bOpqvDV42K2qR7spJ5tSxgi6G7OSZUO9sGhWjdz7X+
#Bt4O+m/3gjWrAUQKW7lnuSm/Eq5VB+XtpDYuJj3OVrU5ig2rtodmpUjNCoQaFQGZFvrkKK4o9kkJJMoBJQU8b8DCEtfN3hT5HqzuuacNvRSGzC2R+YAj66UYNEfXS95zmThIUQlSdBEW/7XzmdjVu1jWtDSpgWtW5/aUorplvsecFqL7NpWDMuNHnYjw9ladpGyu9ZCfSlZNBK8r256+c+HFvndrJLu081bWuJG9N/Ik/o/svITiP4a9r9m1vtj9/xO7357/36H9b7EaX/wAMz+gcZK5G8Ox1S3osyfiO3CUmiWZO3SXWifVq2luZRWcCdM+hi4jRucJCk0HY+rNLTJ6cWOT
#iKBZhk+GUBp006b8Gk1rWzJqca52a/68cWjUTHb+0iIme9+eFN2LmD3ZGDRvVlKz5vutCIpvcp3xed8Wa4IW1EcL7LDQx4iJMwaBpk4ovlP+IgIaxzgl18qnxSn1NbZJQW7S9FF983ypdvb1fv/1bh/+H1m+HaR9vc+UbnRvFykc2rF9nZLDHPX5uFymOkpHJ6dGHqP89I3vbDaiSIf/JBPiw2F9L20lrVR9xoUMhoNcEjBEeBlx/YsKAnERV4LgOcRqt7/Xh3+mrwmplRGjt4VYVpZZkXzDs8cMbQjYHR8BHp/UvnRNZJrZc5L9XXZlsmSWQtxhdjTkSG6F5j5AAZnjIaOb
#+IsAEU98h2bcOPTRbWrWQJuxFVpxwzFc8HNgQCcQ+zpyxN1t+3VLSTfdXYEYY5wAETq4CrHP/2iUq/Q9SqXbr5/wLcIWZN/Ga4RvQMxyQr2NYYt+un8ndrLCiOflVtitONwJLgGvY0fiddls5TD4j2sVLxDvxp6tHG8Ja0msOgR+b7TCNEuLI976Kx4LC7nda8gqx1z0jsa7vuZ9xLUvIdsvXyBvu4S6kcpuUjm2VJbWIxlRu/+uepaqm0WxCRn6iWUl6f3IfyaesDdVe/GzWvwvOcK6t1RpCu/HMACmDxg9ReF95zf8SkRiu/fxjkzWdbtXP5blVPJCuMNhQrAzIoLOjv9w
#/Op/UEsDBBQAAAAIAAAAnF11uSCKIQIAAJ4EAAAnAAAAU2NyaXB0cy9BcHBSZW1vdmFsL0dldC1QcmltYXJ5QXBwSWQucHMxhVNha9swEP3uX3GQQBNITGEfBqMbDWuyZbSNGztsI4Sh2LKtzZY0SU4xXf77zpK9ZiRp/Uk+3b337t7pqucBfn74/X4RhPPQ/i2pqRTXYHIKKVPagCTxL5JRmN+ASG08JoYUIgPKjaoxQgwQDkTKJmdLC8EzBBC+5/BvpuHH5TyI5ot7G7ilRncFj8zkoOmOKlIcMGmEAUWlUIYmIHhMfVhp6mSRgpHmHJM4x9ttbVE/UTOeSLmkpdiRYlbx
#2DDBR6BFw4XCmEbEpjmswduc8MyeDCtcD2lbAznB1Ip3+oPJcnI3jaZLQPx5YoMR6ujksgQHwVJGFQyon/lw8S2YzaKHyzdvv3y9+xxeDDukxSoKVpEbdFhrQ0s/NIrxzPd6H7x//E0rgWIlUbVlhCdbIYki5WCtbcWmb6+GDpmlMOjrWDFp3j0PYdIOakx4Amev1w5pM2xpms8N6vUaW7D3DkvcjPaed/XSegluF0rizHANRpAKBbFozOAZNHILpt1ZSu3sycmOnlqVMzbpF3zSI3jMWZzjCnFgPC6q5Bm6kdKsmSYlbehfNW+98S3PqedCcUddh4iKZLSUpgaiFKmPPV9x
#9ruiTv0pz9eb1nV9YPuYCwNdGJ46H64HQzTGZvXgVpDk/7djJ3q0ZxVe2ZI+r4oC3p95VB3d+nJzaP31oI3DH5gJNcXWx4vtTxoblHXE1f8Be0wMaYEJXV47giHuz19QSwMEFAAAAAgAAACcXTZNflMfCgAAOxwAAC4AAABTY3JpcHRzL0FwcFJlbW92YWwvR2V0LVdpbmdldEluc3RhbGxlZEFwcHMucHMxlRlrc9o69nt+hSZlbqDFXEiapOlddkt4dNhpm0yg290h7EbYIqixLV9Lbsqk+e97zpENtnm015mRsaRzdN4P5W8vDhg8jdF/Pl1dj4Yj+roRJolDzTjzpTZM
#zZkMteG+LzzGo0izeawC9ijDe2EY10ybOHEBBJbV7KtwjW4cWLS9/qh7M7weD68+WcwJoL1LIRH5HeOhxyIea6GZWQimEhMlBg40il2Puok2KrgipIzHMV8CakT0WQvmfFLhpa/cB0DHYPuDEBHh+DxksdCRCrX8JgAVew8zgfLEH0zBevwotSAsMZKjl6G7iFWoEu0vgSuzAJqYioxUIfeZkYEAolKObgT3LKGu8pMAhWToM1JaIoRGceHEAnaKuME6LFaPMAP7PAVMhsoQJl+GgiWRPXANwCRQFPkSxB4y86iYioH0WMAkdwEcNQEbG+zLQoSgIUBO6LSRvs9cHgJ+NhMg
#AO7B4Es+85d1OuBxoXxhVQqHxAKFKrw67HZ5AvIErkG7hM1Vie8hmkBqjeIljctMCo3rzk3nY3/cv2FjEM9VYln6yL/LIAmYFq4KUUyKPXLgZA48pDqHKVcFkS+MaLCemPPEJ2pazU3UOfXSEnGshalbvX2TnA3Db+pBFAxBK2IWVW4WJAUw3aXOWUR20tXn8fXnsTX5oqlNplYtn3ggyECHYKOxikRspNCNlYNUwgSErkJCMefSBx9AhT0ipUiFAekL5E+Ga7avfNTzFxm+B4F8E7Ems9ELFRthUfkKGBn2dB0wSZfMI2QC6MisU/i+jLQEUkZCsLHQxulE0TAcWSTC+0Li
#HnqNgxd/P5gnoYu2yeBAJ13JHLqD/vxEp4IX8oBV6Tc+E3DCaSVVMGuDjurrNQ2kuItppaykmhWunLOqg6ZY0W4sI/O2dGyNPYFGUIqpEJ8tXGUuAC1hhBOfVucRbdWKscTUVvOVr2oGG0eGx8b5J/xeg9ByzB+vbERp24MKyyZelgAISMXyXoLv90FpHtpUm026oCNwn+nbtxZftrYBvXMnYhktwXuDxlh8N43P48GbbA02h+KxWtvAtp3CDdZyEZU5DnddERlHqyR2hcPvYyECERoNS57UaJIOqFbEHKzimzTLrfhRg5UPndG4/+/huHvV6zMHAlZzi+LKkJszc5Smv4uT
#fRLb0MUvnJaRtxLQwe79Lgdz20JXnsUd4KnF4lPxFMimba3xB/sCQY+M0Rnb5MEyw11BkHQRqrZhsUJjTGxDkHEFRCuLCAfEXth7IwJV3sCcfhyruGMdfiR9ULy/BAkbGSbioAC/dlJ76C6nzJ4XBTuzmVq/LW0BfUKoBJvTmnLclP3OJjOfhw/4K01yv4MpOhDL0a2Nwm+PG0pmuigNA56yduBUNs5XBUn98C48LG7G4zTuy0E5Npke3sV34Q+EKJE7kBBWMVSviaHMjPVECIkbQjnEdKJOY5Ap0YcLFHzgWKdVXEt5bbOjo8ICpsNqRcJC8w8GbwdYsrQ3uioJDU6+elU2
#jJXV0M5JRU6ZE5D1Hv3XeTqpP9/ql5WjbVAbhMKZr1hrt9cDSffGuvqaidW5zGGt6Ra3w2cGCffhJy66YVSdVZVh0+VaE4HgYbEs1CzgPggwwFozZiKISuHLOtaKWZRtc5tQ9jh4UYtU8K5Dd1dB+iLn0o33kGlj6TY+gDtMbOU7XUXyEpNpuue+vA+LBeRsySAqRz7H4tMziwZ7j2Wr4KDaOVDn0CxzFxwDNuiC+FZfJVR/ttIqHZWVolS5QNkxkyEKN+DxA5afoajbIgkqUr7eLNOKBVwHxcxT+holf1TdlOz2FqFmWRpwbKYyms68kzmxAJZdwY4mt9HTx+fb5LjZ7E2P
#6mVvwWcSi3vxHUR7Y4HsEXWETVqtZtPB1+kAcJy0OjRe4ti/cOjVxXHQpPEExtNBj8Y+jGet1zSe4vj6DQKcneKms3PEd3ZBvzstGjs0Iu6zyx6NhKJLKLqEokszPZrp0/7BMY2EZ0B7BnYeMZw3T2ns0IiYz4/f4Pi6SyNiOz89cehFW0/Pcbw4pakL+rhs0oj0XhLnly2Evjxt0ohg/TcopJPmSR/H1y346LzuAkTn4gxXOhfIbqdLsuydd4DawQV9DDoDWBn0T+ijf4YfA7syOGvi2Lcf/TPU3uFdpXnXPKztd/kxWNpcxtpQjZ5rpiDWYtFdx4obzfdftjzGNsrEEAx8
#Di0L8/lMULMDgKHhEhshDCB+2iaVjNZip4CAdvuuurKnjxhAha5Wf8ubdhr0amBgt6NX1X+8ZfCqvYTg+oMNVNwHz3TSnhQi5P8aw9AT39lzbTMQ5U+2wZ0i0slPqqiK9FaxOo9i0poW96Xdw/bNx9ODHXlnHSD/YgKiXflkMN2doxrjWAbVGnPEn+DTyLGbViFle8BnX6ELabjNihrCA7buxnRiUz72SmlQC7GPC6DBw+4bAuGDQIPBXomac1+ph3Vbujsvwl5iqh961VrjgwjvIS47YHQFPfxChUxsSc9yQ4UNYB4lM21isOJqpv56ScHOyjBqqXB30mrLuuyIXyQpY3KS
#HTOlmv8I/hxeSjNlDa1gbHlASk/h0vUSK6VNO5GjQrHeA7e3WU8v5NzYFAp4sxYZgwFWCDiNnXJ6CxNmHbwEkIh71FakVjHs7eZopRwUZFpm3eqn4+edFVZGK5W6WVu/Njqimo2oJbO3W0SRvxGttiskL7yV4H5RrcQQCWLD0pr1nEllyfUQ4jem4b1GlkoJxvZaWpsotsJuJ1P4WvxEtlAJZc4M1ZIV6UxhcZTGBWgWFwbvZyg4UxygKzOEy8xhzwkQIGdiqdKOYNhL8dbTLiBNRuwxdztmIJiEFFotyG5lVuZS+B7VkuX0UyFDLiWb/VZhkeVzCnOAiHQeEkWalSi2r1xT
#xTux5kjMQd+LcgzKHXJcOOQnMXCP2MdW2Oimmd9AcEYZWxUbBU3ngi5TfR/iNTbbVjPo5qlX78Hvyfkc9Be6UFfMEryHJZe01yRrn7TeiCj5qiNJ6dmjVel9ofq8vUUsGwLdq9MJmMMCrKIz09UVWgd0vSsJ1KhPa/0VYa/uU/JmOEI/KSTtuo129ec9ZrgKKRnKSXOzGsiJibHC5tb2zTtoX+c0OhWtMEtxvxgFX7Cr0F9CrneB+WFPs6pOIKpzzTo317cfoaYD9m8bjUatUFjaa/c9RQEw5qwSRJbwcBLI8yVUGkcvb19uC9XbqwJabNu2s9HxvOqkeDU9fbc7RH5KFbI3
#yg1XMXu7/DcVvinPXbdm+OxsrDdRbbkJSK8buE8+bv+bAaqAXiFgfKatD4egfdQRTy8M6FZcP8gogiIB75CK6iI1kTzTaAnZ82f3mOlS/Z2FXAslR/P26zdoECCI7L+F2ymr5/Xtef5mPV9zpDBb/vPhjOiq3V6e5y/SnU58n+ANMF5UsEr+XzaW61LqTY/4rYCkBPZ88H9QSwMEFAAAAAgAAACcXRVwkeFmCQAAKiEAAC0AAABTY3JpcHRzL0FwcFJlbW92YWwvSW52b2tlLUZvcmNlUmVtb3ZlRWRnZS5wczHFWetv47gR/56/gnAM2G4jtdj9csjeHtZxnNvg8nD92KBY
#BwtaomPVMqkjqTjGNv97Z0hZbznJba/1h8SShzPD4cxvHvz5+IjAx5388+Z2NLmcmCf8XAjpsWUchjsS84ArTcNQkevAk0KJpSZD/4ERyn0i2UY8MkUCrUjIlhoeJFErIbUXwyskobEWwEBqwriWAVPukZV6O5uOZtNM6GSnNNu4Z0KEjHKXtLWMGdmuGLfyApUpw3zD+7UiCZUs0dX/QIReMbkNFCPtJQ0Vc7N90yAM+APRIqEmQEpAq0hIKnPGIPBXM9JVOl4Ykf0wFNtZ+vMjDWPWI4KDBSMp/NhDJciWSiB5cI+OfzlaxtzTgeDkkj+KNXOMzcdGqtnud6NVsCTdtvJk
#EOnTEZV0o9yB4JqCoN/Yrtu6W1F9uWz1egk9fu5koJnzGUxAWl8twX3tkZZOtEVQCfYgRcz9gQiFJIMd5SlfyXQsuT0X8/LZnmSbweJZ5INFQKcR1SvykXQmtxfTu/54OE+FzIcp3Tl77GRrJ2jFj6TVZvzx1LrBWAg9t1/7UaQyJm76Dbl9+2nL1rvFe/+nxWLLWkWWwydmuSbP88JSlz3BArPimNziQWXnbE/Xkwz++WQBP63A+2TM0Qk9dE94HUeELjV4EpW+spKTFcO8PUAF62YFkpK/1NIMM9Mc+NXuMiEwFBp2UO8Nv9S6AXp80RNc101MYySu1uEGZPzKtIO/jtlD
#oEAInlFGxMqbxlXubcT4JF6gr1bd5MT6Ui9lYrydg3bEYb+XWOY9/IDAgbFOo8hekUfTgaUubt38Nfq5YJ4vGPbdTvFwO73DqruTpoUnpNOpV7jqPiWN06/HxFqEGKjqTtGRldiwldgSilxU0RHQFMUDcbjQsJAp7ZjYtn/TqKrs7pjcCGLh7JQsAVEJsmfUJ2IJwUODDcrpGvwGxSTxWcg0vOsBQvqBZJ4WEkOOatAQlPd3hD2Bx6mCmBu2dS4hZHMQYp6nu4iR85SNM5RSyL6F2okWEfk3uY21cwOn2OgL+6g74AYvWAWismKYqsYYu5nSF0HI/ri+CQ40+4HNLQRlZ1Gb
#nj0EdUPc1iH5XcB9cJ35IJYScuwXJhXoO089cl7Ek05jiJfkl02WB68ZpwswEOTm5cu57CRXK0jiiTj0CZ7YgsFqSG81uW7M/ILsfbrLoLdk0rxy45hjZs9LNSBaNfQEKhIg/FjZew5AZkXiTo/8lXSI45iNO+m6Tg59nwI9ED66QFJP3Ah+FgpvjcKciakgzHPJwhEWFd22t/FLSANlCxQtChhOsJRyRskzUGLqJK2/eQSXgSWtN0z0Do7nc+D7ULE5dzTQGBRKTVcyrjVsIsEdJrpnNiZOXz7EG/CsK4j7ivGOmiJxsJJiE8SbzH6xZ5RO7VMJSnuId7YwI61SjZt3IoQy
#SPvbAOIc2YFXgb1TzrnDfrv3YGii/LSgXYIsVfQgU3fEkdkS80GTfbQXczDiEJ7ap25BH1tcwSE+wHmfU01rotkcNLlmPJ4nhKoUyG7I162TGsb90ei8P+3nmF5ywHbOYN1TBOHF5PwfcQDud0Wh8F39aXxnCqw3CjhUaPMpVeszKv+nsqZis1BacPZq041mZ1eXg/k5U2uA+9eumk2G49H49uLyanhoabqyl7kJoAij3gpwOMKcFfCc45TDAwOskuRwWZkQP8XCM/+xucdmvxyTpEwgzph5sVQ12a+WWz509rx9y7EG18+pXP8q6a7C6rnyxqMa7FK/hRJQXFg0yDpFgxdp
#/HaMNp1T0u62vwHCeSzCPbnXgEYUKqxWrYzaGC8iSL3yzy8hzAAZmwQVgcK2fi/Cy/7t4EWYSUuJ64nd9RJQN2u6XTKFphkfndDEie2GCacbqD64ryyEUrKiamXLPD9YLqGEQM8kxjUhNSACujmZ14FSuAHDzHb0SXXoGKvZpu2EbFdYRiFYxxLo4IAAwiOoBgkwT84KqE1FmfJLBgTQ/kFFlUltp5v6YqVWYPXTd7JveD//NpidzicQftARspeLJSgZOh/IDVoFVhd60z6ItRjz7S8d8nzyJ4u0p2gbkv+muBQ1TWKJI+jkJYbq/2Prb9WlZJMcju6/ZTBa9BIDqCXHqYNV
#W7ckyLjfeo5NgpNFTq7FYaNu+Sd8WalvXoztKrzUgkmqcRWjHAgs+1OTnLcVXVtamPSdkEWsTc9aKo8woKujvkKtn8z8fqQ2O6xcxrhmOoZ/yymlMY28oql5RTapbs2qsQw4Rdbfc4ianNJ+Kgn7wgycqJbkYBw2BjwGXFUCINszpXAHCuqEbCQZIDfjnokezNgdIOJofroANDUDVDgFGpj9Jr6TASxOJZKQNp1hqakFx8n198+Ewa7q6LDdzpNiM1wa2+wllX2xvmipKVhSVd9WtBQTdVOF8VJ1kc0mjReaYU4nVelAndF0oC9HfNUwecsXJ1Cp8bOp1jlOdVjTYMs6aK9k
#nfLRZjM5B8dFJQmG9wAKPW1mCX+vJbJDjBxVLUCWVA9UJBTr9qqEZjhit3ZorGl312jjQ97wek/Yo62Bvh2mxKvreVWdH3GOUgKoTGQbLVeOvuqcpzr/aFyMRjcrrPVLZM9HoOXPTVdZOMhSBoXev3MW0LWjlTLTPQZsa2tQJKn0/ICIjfdV2ZUElBzv37n7sThuxZTAFizxygAK0UhwFeD8Cmtc32wBzzfQxcuguhl74iAJtH89IPf+9BT3e0YVnka3kfRz8MiA9kqAitdQwwQcAL6R+gvYCKj3j+/f9Q5afJzcCaYGzXJ0ZnZbThvDb0wQUNMfnNj7PrygszU55bu9/Uf9
#cf96OB2OTQ2YipuaBJPwXbNkcOwll2RGCyutygcLpgKfrFExfQSoBblszwvaltD38LLnD9xgcmH3mXUcgb0x/ZCAhSVLWhX0hH23QkPTzKiinzSXjdZZ7Fgv1eyruTsE0JLdawBJiqPx3n32szJztfu2ga83r0rt2Ku7gMI5X8SkDkz/hA6OWXVkX+722dVm1tpMmi+kviY2Bn0AwXBC6OL+wbYIbMj4RugLbP5TuLvP6fKjRdq+lSz5dQLAZhNzY47XdP51tZr511aV5htfZw2H8SDTA4BbfurmLOyOJreLf4GK7ih7ZxoD4oTBGpoG+5DttZrmc7VP/SnZ7iNTorkA+rFU
#d9DKqfjXDlmKVi3X/tnf/bGk5IB2/wFQSwMEFAAAAAgAAACcXQPHeRDZBAAARQsAACUAAABTY3JpcHRzL0FwcFJlbW92YWwvUmVtb3ZlLUNvcGlsb3QucHMxnVZtb9s2EP6eX3FIDDgBLAFriw41lmGu43ZuG1uwnTlDHAy0RMdsJFIjqTjGlv++O1Ivdpyi2/TJFnl3z90995x+OjkCfMLp76NxNB1O3T96rqSQxrI0NXApYq2MWlnoq1ykynbBrjlMrdIcchbfszsOD4JBL88fO+4s4ebeqhweuDZCSXc6F/Ijt+GRD3gxmPYnw2g2HI/qmHgjURsDmucpi7lxrnLNSyQ8
#eRZzI+wa2EGw5RaENTxdhWVMWKFjU4d5CaC3Kf0PL0DJdAubtUg5voeYSQTF4rWzzYxx14wqdMw7wGRS2acqZmkdCP2wdMO2JoTZmlkQBl1uqUwm/Gow6poZtKZ7K6WBAnhvmJPQPLYYNFMPLAWrBZYDawBqRRiysoz0vFdYhTLR4YXxNtwhNSxD/L56zGKeHQTtc6Njh5aiY8GVRvgMf5kitQ6OsCGM8epO3RhFoDRMvOZJQR2hmwyMuJOBkGCV6jZtLKTH3NwuGlahrxqiFRknaHUo9MhjhZVQEtusijTxqM1abZpDlmQYM9cqy+1OQeZrLquCINZMGCPkXeewqr6WB1xw
#kVZMIEixcm2tYdcxuLR6C/xRGDzGEiBDpLKw5IC5xvc8qXge9Sa9y8FsMAGW57X5GNMqo5czVZOaWrjClBqaHLqyTN9xe2W4rj1OOYeJ63zgU0dzot1heliSZqCofYRis1ZI9ahfxRpfzaKrWSMH0bRfIOuz8fIrVjB04UZ8E2CUia/muLCxynh4dPLz0aqQMdGtQlTl+JfzlzPNstPa9Y1Bdsu72xYWqHP4tskVzuEUEwtm9ZsPSjcAzpztmU8AG3dKDiHgf0K7VrCwRNI+K7HQo7kttITTEiypWI8sydz72MGwg8cHfPIBW04ThgmCbF9H7/rXo49R9Ondj9fX7UNA1eVd
#FO6CibXIbRc7iDGGVZfwGrRkgZN0ftDj78OEYHov8qmfQXSMiJ9n/mIngV5hQuR7L9WTklYrRlKBQst9s4WM0yIpZbtiHeoFf+A0VMgu4yRbFbY+LvsRlo6HOE29SURWEoXBu8pQF4XkwUYkHF6/CpaoyPVEwj3fep0Cg2nikKM0rITOkNxsabiMeVg3IKAZ/UaRsZAoKXs3IiKqQc5IyzDcZ749bVNFkT10uS7jd42mW4NrLC/t/H1H5Ukhx4jQQ/G8/ibbwqEZYzm0+7NDnBYRe8NwIZ27JG8G8kFoJTPUqNtud2jevnkvbKQVblRDVGpPxx9m895ksJiP52/fvH41Uglv
#wxPw1PDd8/YOVUjumpgubslIymNoeQbBF2G5ZmnEcCEd//r5y2V3UYNb1DO4KPfDol9ojRh/87q0qL84FgcfHMcQDLTGYfdEwy3dSGkDMWYWN/QNFhvRhJdMopxSEcJegcrl9l9IQEfKflCFTAaPMc/p7e2zzP7jWLyEYt/hXGNlAkx0qbDCx3230IgEblnszUsllQ3B3arpQuuP42fR9sZRleiEn5mUGQsIunB7FVBM2Zbu5IWtdhVxjVY2qT8drhANk3ekEKIcyFbl9X/pzt+4JUgbAr80kB8E6oc9z+GFMPixtx0xF6V90Pp2mWO5z1O3cP/NF9yGvgKE3dl17vul3oL+
#C3EfTC0Gw8Qgml9OK6Hu7LS7ZEdldPR09A9QSwMEFAAAAAgAAACcXSMknZCPBAAA4goAACIAAABTY3JpcHRzL0FwcFJlbW92YWwvUmVtb3ZlLUVkZ2UucHMxjVZtb9pIEP7Or5gjSAYJ+3Rfr+2dkkBadA0gDIqq031Y7HHYxuy6u2soavPfb3bXNuYlp0NRAmZen3nmmby/6QC9ovjLdDaPJ7H7ZF8rwYU2LM81PPJESS0zA+P0GWHHGTxx8RHNEPbcbCCTKsEUFG7ljuXANJgNQka+a5a8RB2fYTSO7xeT+XIymzZJPjGR5qgBd6gOPnpBLoz+TkbABdwWhY6+aikiWLZi
#ghT5AVQpNOw3KLwn16ANz/MmetUAlcYygwrofVU4lE13Q6AagBnYSm0obkIlkO3CNoNhjDkmBlNbByRkHzXRR5IKF9JsuHj2VYQPFgjvWVdUakyHsMaE0TvChRLJwnApPFwUwlsajXlWQzW/Xdw+jpfjBbCiaBJaAJxx1UMLKSOPHUEfo+cIgmZqkXUKBpfBDVPPaFYaVZMjRqxb91mo8dpxtlrOV8sjQ+bxfamN3M7WXwmjyPlOcR+Sy8JTYVaaRG4x6tz80clKkbi+q/Cukx8uWMEU2/abuH9rowjTf3rU/PDy6bFq+AB9KjFcNk9oAMfsA+c78NXfNBwxdlQe/NTNXmEh
#Fc0Y1of2gIagJc3FutCUGw+pjg4bVGjpvseaGDyDfk8nihfm97ltS0f3UhhGs/kLD/3gjCHBYFBhYF9PihsMP1keduMXXhSWWdWwacfAAtJQ6S2yRd0mnkJTKgH9q0MB+2iSuqAeqdcaKUs0WVl5wCBnVBQ5l+hgoVmwg7UpSkNrISxANAK7sdZ6b7/MINkw8Wx74Maj06ujfrggGYS2Oddh2Jpwe9o/wW9j6AkH4Wdb1G8nkaMR10XODlPmsgSn0hWc2j5UavJQU5McFvitRG0cPVsIBy1okg1aBcrgdMMgITvl4YqNVNViShLJDU827rltL+dUdVqJB2zYDlvUcf0LvNxe
#+HGs+3atkXRqIhKSq7zUfGd77ZE4Ei9eO63R1y4dmu37a0o/yzJXs/QinpW51VXX8rnsO4nb0zixGflRc+yEr8v8zCo1Fzv50ugwt21rYjIFpBYyrrb0nVu9EyGHQiF1alycTOa5tOmdjFd1HAtgxuC2MDqCiYCPqwnJeUpcTT0dNDAXZM+UsCG2qLWVzrX8/s6S9v5z7VAoacO4I7dAlrp1jKgL519Vy7w+0J0g1LYU3KMXVsARNUyt1ZVI+xHfguY5NeTy0fVy2mJvX5W2EiR33Kg9G7iq+JoGxwdNPUd3UubI6ED2jCrx9B5eDDV9B3SxUO05UcUz5lydr/K/Uqm2vH0s
#OW1vKvdtCevRxMrcEB3jjdyHjx7nO/kd6veVZCsmdO5whJCUEc6VsbIm4odLbvL/6+ZsrdNdaQwZBV9QT2UA4SSxn548msHxXwTbUFVziN+cfdBu6FyXuyff1Ao7cfw+l+RBY/vaOf5GwtyljR0XLg9AVSR0zxeQnVyiCFbXzsDpKrc3dEisJE7Qz3S2hMX4fvb4OJ6OxqPqZJyV12/oD+Hc0RO6T7LMUzjIklTs5e1cp4X/eZ7vF+gffhWD7sBDfgjeOoKXp+y/gK7uVy19jtwkfP8CUEsDBBQAAAAIAAAAnF2JklWtYwcAAOkTAAAmAAAAU2NyaXB0cy9BcHBSZW1vdmFs
#L1JlbW92ZS1PbmVEcml2ZS5wczGlWNtu4zYQfc9XEIkB20AkoO1buinWmzhdo2lsWPYuFomxYCQ6ZiOTKkklNbb5986QFCVZdi+oHwLLIufGM2cO8+7shMAnTr7cTWfJJLFP+FkKLrShea7JVLBrxV8YeeGUfObiZ2biE7ftepxczSezxWR6F3Z+3jBBzIaRsjJBuCYZWzOlWHZOGE03xFD1xAwplFzznBGaa0lyqZm2O2GXMmVBmDCKMx1Mmw01pDJKReYW1gHCW82fRMRF7MLAdaVmShOqmHfKMvLKzUaWJth1wXHx1I773AXDqlB2mIhiW/kCNtZKbu37a7amZR5yOSeQ
#ig1UsNfggaapLIWBOkgipCGYfAibQThMxWSxXzTjcgCDOt2wrMzRr1SEvTAIRuKu4AHTdH43tD6zc/LIUgrv/MERKfJd7UQTbqxFTMTH6IyoUuDLONj/AO5cLBtaFBDXa/ec15SDSTDnnUEKW641FBbiKI3NPGwDD7Ag2E+pSFkOGbo6pCWgBYKxaYEdG3ddBWvFe4Go88za1owqABeHOmtZqpRVOJ2N5qNfx4vxnEDswSX6CYfgjRU0faZPjEyu3QmPikLHv2kpuqYcnJa6cQgJY2RuARI5e7C92jhdLmbLRd1hs+Sq1EZup4+/sdTEdu8de41gizVB82lpUrmFJM5+OlmX
#IjVcisp8iPubNVhQRbeDYPteG4Tzqgfpnnd/rSMnl2QAYUaL8MuNVHUEQ7t36DI4IzMFyINDgdwy+apdhWgJSVDDU0DArupO7KVmW6650nVzWnM910kJttfYdtcluW8XZfX+Wwj+F7abUYCg+1yS/sdfxl++LpPxPHnwLfiQTG8Wn0fz8cOvPFVSy7V58KE+XDk8fQIugCo+zEvRD6Y/0bxkd3TLKtNV5Da2et20YIriISx2BcN11ywHPrHb3ao3X6iQuu0ly1K6wU4I9prHCHRThgUri4waaAz+tDGErg1zfVmjPnRau4KOLasaduoazxKPsStZ7AbDY3vjug6NGrjEehV/
#hxpoWPR+0HF2fshyABB2nHSo9vxGcgrAeEHPljkBonSHawrgCyhTRZbckcYrvlyTdEPFE5asYqheZfWy038kgiYg2AkkagC/2QTRdTe7Qxn/CU2aQyEjV08S3WLw31XZjcKUa3CiYCzTwE4EOJuvoUvQ1LmdXtQSJqyWgpEto0J7vLgDx/xegctxBmax93HLqIUVc/RfTR1AV45WWuyKmwOtkqwMEy7jCsPfgxNfk0GE9e7pVPHCXFzZvXP2e8k0js0Ig27Vjf1O+qM8xwfd9+/9ScR3mLg7hU+N1N0q56daemPLMCR1tyOU6yd7wqKEal6SiXiRz3i8ZlOT1kfstQaJWRD3
#PS1AYCP1VG6h/f25daknSmzKH3KZPu85rum1JysoDDsrfFhz9sQBwrsAGhLVX+v9BBfeQNKW0vrvsp2gW57+1G/ZfTvpfoMiwoRrR/hZcQMVoUrgAZ8uBX0ETWUkgOMAXx9iaJQAIFeCTLkgva+n7fK3zwp5xqiSHYjwrBqlGXdTOZfy2XoI7ixK+d9ObkcGnvksaFuKAJD9yirgtsA7gFMN0zGoWJhqs6pTGnzwL/s+mog0LzPmhwgi7CIUZPSoGfQJLJG4SoPbIUD5WMV8pdxfBQhUIiw9eTs5eXdMkSe+GI42Qy0b6isow8Na0HMoD6TRlTTdPIP7UVOG/oNuNBsgd0ci
#MfmwQ1q0EtmKONzmuMsq82PyKNkB52zjD1LmwIwx6a1BfDYILhBfDaJHAMmGpc94ywAndmmDSz3ZWv9AlTBGwA6Y9GE0RdY/Yui/qC5pSed+tep14dYUZ3ArSTer3pEz8DO059sg4Yio+4TBMzcw48Fzyguax77ZJxmsgjeriwtoRm9tMIzRoJv01l6baHtYi5AkDngUh1d8O8ESAMpJdAUDW1t+BUc/fP91We8gEVAaqpZ+UrCUU6Trm9FtMgYGHisFwtJX18gCZinc0BSrRin0SzdxEsFZ9b7GCajxCI6smfzbsNFH+6x4lBEtPgAZHJa7i+EG52l11m3eq7rTIs97c4eg
#yzSF8bbHg4Ase7kdNMuIXdcq69+PuTNXHagSw4rp+jpJw23ZPnptBJgHpxmqKXyE65ahz4D7CuX+qhsyjFveatZcwIiP7DSKbqF2iub24bTXSia+lal7M3wAaXVNDX2wPzUUd+UpfInZH+y0iwBLksCZhovAii0ceiU6OATy6ieH8jVnatWKExAzjBcKJFUOkvqgibvFyBHXatjohzaCPkrQd6ejzMpzuDNMsQXajGsHCX6xpBsCj+N4b4D6f3kcuuSQSkMhnCzafiTLugJ1Nd46p4dM5QODfgQHC6qf7YibZH7IOVkUAjg49Lq/DQ/IoDOyFDl/rrSnVe363NH9nobd+8eA
#HxWtGa4Nh1c4oaAxAcdOIFdSt1U7L0hdhlWs/o6q7zHNlb2zYFhOjB4RUvhhOEe+7TWxmy7/W3G1FMuRGd2YXqR/tL/6BzRYN+K9eNuqIiwHXfEXUEsDBBQAAAAIAAAAnF283NUA/CEAAG+AAAAqAAAAU2NyaXB0cy9BcHBSZW1vdmFsL1JlbW92ZS1TZWxlY3RlZEFwcHMucHMx1T3bdhvHke/6ij4UTgDYBELKztqWI0cwSMVIJJKHIC1lSS4zBJrkmMAMPD0Qxdh83Q/YT9wv2br0daYHBCUnJ4tzEoszfa2ue1XX/PHpEwG//vhve/sH49GY/jqU8/y9VCLPpMgLMc8L
#Kd6m2TS/VSJZLMQimdwkV9DgIlFyCs1EeS1FmRRXshRqki9k/wkPezA4HLzZPdo9xH7qdapKej7IRFIUyZ3IL/0BRTqVWZleprJQosxFQesQHdm/6ov2m3RS5Cq/LPvfp9nVnrxV7W59Hl7FsZIFvTnyFvVcbAxmM3ylNjbFxnBZFDAd/g1/wj4ToRZyAtNPxBIeZslc9sWOvEyWs5LWA7ukQZWcyUkJO4e192iRyUxPbBa0+27w5uD1rgfO3lj3GgAkxMtObD+b1V2+lQlMWrS7aw7bM2AWnT/LTBZJKXsD/ciMsX98dHB8xCc9vlOlnPe/z/OZTLK+aJXFUorbawkHNJsJ
#vTclJkkmLqSY5NllWszl9FuR47puUyVF6xJawIk//e7J5TKblCngQ2xtv9CMi6RI5qJD/8ZfC1c8g+Vt2kcnqixg72ctd5biBW6o7B3ZJ6/yAkY95AV2qa/e4FPxQ5JNZ1LIZHItRjuAnxM4yAHsZgHghGODZ5N8OZviltTkWk6XM4fGSsIu4WhLAMyiFDCUUGUKwLiQengYJy/o+JW4TFLoS+iTX17KAp5ewr/hfxP4p4bfJvSdJIBTiO84BwBRAarQ/pWU2WiqYIcvf7l/YkFChwjPOjAUbaSDj0WaudddDVL8pZei08vy0o7XH+ZZmaSZ+qu861iIQteu381fwYnf6gzm
#JmQIm8Ib+4AXe6+hjgtoqUmRLsrnB3jG4Qo23l4n5ehyI5g9vrVZZWv4e1ukgMk/5ACTjRMe6kwjmQA0EAfMQJ7TCBuiB9ghr4p8mU2H+QzOY3iXZN7C7T8LWS6LzNupfofDDKE7H4GDeJ8eajw4JDwQiyK/KqRSYgF4Ci3daQPR4MaQeK6T94ha74EkZ4B/imdZZunPSznw50IsPzaPES+ik7cU0IYhLMYcMyJMgRx0emhoF0dlAmldJOXkeqTUUvr4RkeXLQHFe/JnYQ7RURd3gCNpfMeDCTecRkVuDaIDiBYYqQSGa9fljxdvYUfV8H6Dx4/QQFRJxCzPrgQiC8gSCRx7
#CRzrTuDEgHMl/CGnffE6z2/EckHczIotZAibQuWGTcF2Pgz0QambdAE0miNHY0jbLX/QC9PItgfyAddI4LP40rsqxR9wb3iQTZ16Hmfzudy9kMBKETB0HHrnZXHnkcOrtfhBlSSHCex5digBr4DjT3GBBveJfftEUUWwE0LKgyKdJ8UdYSXN2XU8onFaaD27Gy8vxqVcDOEMLgAKIKSAp1ZxH+G2Xd0B/n4nVg7GYqFIMjVLSPT0gN2INkEdsArXr7u0iS3Mk3JQXKEA9rfIpLVZXRVwq3qraqNgxffNsIgjecAlo/y5yv/GgKELGIsOwfKaFFQUWBdjvkhBUZsBnkzvnIDr
#b9SGBUlXplmFyVe24E9toMpsNmj2VOxnQH4gG2fJhFifTIoZaHLwSIECxUoFCj/AO0DoZFIywRJ8Vb+CfXE+02eCZTiFPTzWdmIEWPsVSed2BbW1VH5llJUXhlYPKy8CcWeOk1lbZQykJwPMKgCfiiPYdb4sJ/lc4skgEGYJwBMGWDIjAsmL2vCyXCxLcVnkc1YTzEKgU3qVAeFPK3Ayo75AMqnuC5VBRpImfvOrYA2tt3/xE/xH9F7jsrYb9qwnq+y12tY06+9JOVWA9ADcH0kmTRINqhoexsTW5y/sjLX2tTX1+aSZtYRvhvl8Dk+5QWzyZvQ5tqtq13rdP2n+C5l40xKj
#2/dmb0ZxN4eHYKt5fNA/4PexsZ6K4bUElsriMbksUZ/xrIBNpGFU+4G677Qqi1oOSmQUwawmO+EbLrJ+xH3H+bdqSukCGI5uqFVhkokPcNeRmfwhJkoYeYesDOnD2HDv00Qwxvb7EXYZWRRyjsrUbIgdpXO5D8T8xZbo7eXZ97N8cgPtVmANHgzJtENimIFe547obQrKyRLtEoD0e7Bfc2CmyCwmjOea3cKJXKByDGvKKkzDU/fAvq/uKQY4p6cbQKHaUT/QJuqytGAH6FtooYr7q3gLWCUNF/pFHAECI0MeZQxbAjayM1Q9zkXP9qYXtWO5j8pQB8OBUNdowWXaFkT9PJ1K
#AiMp8CqPgJRhScpnCRYIdDM6YuzXmid338uxneeFePTebWeNYNPHgKBxYTUZFuGd5s3gQklgBqMM+P1ktlQpYJTXLNwiKfQxTmZHw8V3Vywtqo6YX4USLJwDzh1MFagAsb4+QzjOkouZRC+P06Jabu07qQLF5g7V967HJiKm5qGcxlf61FipaP8ZT4CCAYkFqWtkoYkwTICQsFgClZfAkEFPIi9GHASmj49kr/Qzow00EqbtvYpmHNJUmFSovtqhCBcqTU/sgzPWV+yyG9SQB5B41fgRXLbi9xOQtP60SQ2o+xg6wbRa9IG9vdV94rpephkpxb94QvkA2I8s3hM7WswkOp5u
#8+JGSOD+CAiwhBMU1YZbAQ6+9/QtQLMiv/UUbMfN0ykxcn9dcIwrLf0T6ER2X0B2+Mztvd4XYb+EbZBSVwODr4Ggqmw1iJ7xC5OVn6IbEo0Z8rCxq04p2OEmOem0s4VY822ivDF/WkJv9iVPcZQsJ98BgMxzFBxdwxugN0Wjo6PmTsgPQHyLpLze9EZLkRNOSXNAyQEa18zAGWa+hjVIGIS1J5XPtX50CzzerMHIF2/QTH5g1wZo6hfQ7hKAdS1ktpyTDxfGuwIio/WCUYfMA0GCi2CLivcGA7hjBqoA3cTXSj4g9xoiCGNH1eDdcFrX/RNA6j/G4gUocdissS4WAkbFvXJL
#PldAcT5BPrAG/3mzQ98wTR1uoIng6BaJwlhEWXXq9Ju93mNyd56c9YWFko1EZLR9wKtNXitIA4wJgA68KMAERrSrttb+ItKs2IMOaJbfLBfaSSzILwxyAn1U1zCzxgNYP2AkOXMUuZ8WqDv73vRVriTPq96JOM67MReS4Uij7H1+I331VPTGhBD0d0Ue8Bx67Ir1DU/0qtj3S7qr2C2KvBgYI7s9LvNFO2Yx6qNEbtg2EZp21FCqztM3zaPuavx1DPAO3LkZOdzbz2Yp6MA9f6G4ym7fg/Eahp7dAQzW9uJK8U0gIg0mE+3y3ZO3Ru4ZvJSTJWgmd/0DOM1JugCptHekO8Th
#H4eNDpz48/WNp0x2TppnM49GNhx31u3/iM6KFbBwgNbQfVldULcfgPNe9AbFFXC4jPX7AGvd+BMUFx4YWWkD++0iB+PT09tmMVdvUmpzdoKmLWI4yT7SuCRidClnd89Bo96oUsc6jG9YSOLOzITJSCB6ZvHhW5aWlnl05TEqP0hWZ3+kj1jOVw+UWoFnpEB9CNZ87BjWhlPiJstvM1wKhSdMLAv02aSYzjCkgfFZsPVZwfC1ivosDe4eahYLB85RKtOpEPi4J8GMpP2FRD0FGBdA2Mg5fLlqo4Grx+7XWXEmbJcJiQTPoJtjpK9QrGQDMQe6U4pO1eQ9DIhYFjmduoFk5zWh
#HxM9dNqG84VWdz3NpaIQxoTVatD+q9boE8bRZou0Lu8OxkMAdj5nNsOh0ApagikHhIOeSFiOb6Bu0txosdAUYDjf8nz+4mkW2gA1MmeF8iz0CW0Kz5DioVF2omydBtsgnY6GrRoym2gkmWWX2kbyAUDAt7aFoTcvsp06bVCvNBS3yJGd7rqvXay+oLW8wkpcIlMvhH2R57OzFmNi7XEDqdTaBfhce9uEe1rkazZ2Eh7+2UvHSTmUAwLC8RgGOGkr8NwjJPw1LBtbriJ+YpT+TrBDnVRpRRF/A66vYaf4C5wpFKxlC8428BAuttcQudZUeI+Ni0AZs8O5BBBxfw/MxcRdFIVm
#jHmpqXNndzw8HB0cjfb36IHuiuyC+JDzQRhbJ9EKA+E52SlpyageRH1cOoPpiKYFzaHSq6wHlKI9DyxtoSHptVpjzSitgx5RpEK32eTXepVgnkADFfpKEpoDO/Yo2cYw62Q6T7MU4xtlXrClRmP1SDuBNfZAD1kAbyZeq4zbeI9V5HBLLoQENI8iT9tf8Gq6LIyUsGuKJiFZ9qw3s7A+mXA/j0o6QmdvvizHlDrCpueb5EM6X85Fmc5JO4ExgXNSVMc6jMwa3KzMz1zWESvvudh+tqUTUyIqggkp7i/QWAQs5m67HwDoKMwR+ncit2/ZwkU1CGyZSyBAB9gAl6Z63PqMGIIc
#87EYn/aY4+bSopkbKkAtgPM1pecgAjtLHqlTt2/QL/5NErtWydWxlHHh0TdMFdFZ6lhoIX9eppgwdLjM9gGPDaIbiHqpRZHzMVpNeV3IW2iAx9hMU1YhyZBR0/CBnrPMSN0Lg8hIYQYHCIwN3CGa+sWojWb/asGJ/nb3NM3Ks1ZITcCSAfu9NjlB++TsrFVHfE528VPJblMwH85aIcb+ZrlmrYLPTmMjx4P0ebLXXr9piMDyIPy32kfoHmiSfFEZuz/i9zRCD05jRbJVW9ueDzXTWNL2UrgiiTvOOeJ5VSNL7taMNDKrxYbmcoAxMiUECnJ0ELPgFRz4FJPzvuWINefnYcML
#69+qmWiduKbWczkqotektLA+2AsVE3pojE8+G0sOuuV4OZnAkKzFWI9DC12Fw3wqAwWCLO8xcijyp3AfF35tqXxZTKRTirxXqRqDvMQcE3xBO5mTIdz+r843J1u9bwa9/zz7ZXv7/td3B+7PZ/fdVtue5RrH2Ihi/mGGzqMQKux7hzU+zpfkOEIrCdU1O4VOhkCC/p24pS14vKnXA4VILsoew7CXXBVSoitBwatpqtBcAykEll0CbOl9Wt7B85SRAnDj2Xe/267P+bDK7P92vSN/PRgf7b4bHQ33d3ajjffNbvS+HgokVH0jhAEVxtiKqB3mxwTIeG+1Vb2Inv5vq6MD88FZ
#kve/8qyve1Tz0ypeQI8I1h7ZQtGO3V5m5Jeougorjp+a7oS6RIt9LniMgOjkv5/g4HZp/Y16QF0rtegdUGJwcDDaGx8NXr/ePTwfvh6d7x4e7h+eD3bejPbOh/t7cMxH54Mhau7nB4f7P4y+Hx3t7ojO1oevB9t/2Nr6aqfbr8zwVylZNdrNrsBIvhZzkLWoc7L3A5VkZ6/iLiazlDCZdP1pnrVLg5qkKxldBndWyQeKMBznFbbHQ47W3vY3X339xRd/2N76SouKWEvDdLY+bP3JbLDF7Wso/LJ24hpvunYc67+yzAj3SwoFWw2g0Wumb4cyij/wqgzZCkj069CsAD0WSHwm
#r6RqP3C87JlzYxceksgPyFHEljkRilltslsEAZ9nJrAxl+jXQUmgWJvenV7JysTIZIf5Ip3l5fMmrNp9tzs8P97TrwC93rwZ7O2cvxqMXvs49cVWty9GsHqDOKh8GUeu5xjgiS8wO2R2m9zBbpFNELxw/W6n2gT0wBBJEQnQxWLL11+y/NhoddY47+en6rPT6efw/612U5i3u2Gbd6Btlxv3jP/H/3UoOWJ4XeTzdDm3fG2sT6L1BoeR6mT7jCPQHkPaqqflvfVsWo13SiYFuocFi5VNG30HDEOKTEApLggLEQbWW0cxLetLCmdBzdt0Cs+DPF8mD4DmQ0cWY+gsya6WcNR9
#TqsEaua8cesYTKqnDpQF+KCu2cbW28KFKU5npnkpc0hPVk25pIfaTUII4HQQBGZ7rhT+2fY4NYvlKqOu6TUkvABOs/RGivZnp5/x8WpH1hp4tHH61lvf6ds/IY5sOOnj5q9GC2g9K3W4MB3OYv85SCZkB2iLvtFk1+MNWHODjPupIKBSvPezaMAnpgxHxNY0nWrXL4f56cAwPl8R+9oPEAYtQijgj8+oYTFrSFE2P1fNcu8ryk+beNze/jm8eT0aDlBmjs9f7R/vebxt+0t9NwG2/oqcIi9EnPU8236mdXJrlFbUae0oiqvozroJbUFfHY4nUnKLTl24kn0Vs4TiN3Oq/Ws5
#jzzUjuRlsDuSkDFU042vg6jSRqY9utwggdqq9sNOlMC0EdWsOA9qMKXcBuOTiCGG27W31CBh0mO1EeMhdk7jut2sbmy+G2u/bElXTO5exAkQcQysyyqiOFRnEVq91mx9Q7O6MrfOyoq3Brh86xfYxX1IT/VE3srsNRTxUb8W7/7tb95UYLOii82a9r0bdbZapyG6DNKI4A38i3C14eoHr8+MYZUEs+DaNRC+c1HL4/ubRI/tAww2uqdPWfaxGWutdW9WIWdJ/LEbCnh569KIboNNVaIgcyHqt/K4aaPY1Rx/UgkKPdCLJtVpxIGA2GJGbARIV8sj4/KkuOR1wlF60mjoUuil
#Cd2QfufHN5zdoaOvqdUP5wkoAEvmgYnJ69H70Pk/STyG5VacSVwxi5RAU2Kgep4fpo0ATN3o7kiJxDs/OkikUPnXWUaYCE754s55azKV0DVWieTxGVgus46ryI82ruORM742Db1mD119fVV3XYhBvVj4MHYe3cbAHpEpxpUWsB0ZCdBorxTHDNCHTmqUwjSFeSxEsAdGY+gfX+WZibvKncN73/mOtM/WJXNSJhOoi8AZtPZc1UK8O57YuOnOEr08woRErX1wjhSgl0kZepNkoA6jc6o/WJb5nCM2pOAegnJaTM9IxGC/iBbtnEjU4CjnPLyOn3SL8xpvxPPnI7UHK98v3l4D
#6MaLZCI7dpHdpm2Eiq5t/0Bk15Q+8MK6Xj6hSW36vXnoJZV575uivGZwNvGML8Tag8CVyPNwe51jTA7gKCgDRAmOWB3quGsiLsA8vKH2nPgK/8JRaJLbdDadJNB3cp2g8xNkoF7PDsdIoTtpPuxHEUGOLV09W5FuuBmk2aZKu/LpT5qDRiEmpLxUHWd7ai7EiZEYloJhdJ/3VPXBy4l/MDXUD+fGMqOqFSSGs3QBUJkv+vZf/8YlJD4y0riH2MVxPsO+wsStSLDOZOg+JlT3aYGzhwkc1TISiSdvNUYfUKZWBu1NFMu8GVpUr1+hDaxvly2oMaON7dtE5wiE5zZ3CUgK0JsJ
#DV2yesYoeX1UYKo55JSanbqbqSP7yN5JrVyzjt8zt+L74absaXGTB0Bce1+VnShdNmZ7C3UgZ0AAW1Yk0IFit7eefakVoliLWSmePdva2oolMptbGx8ZhdIRKLvlTWO8bAZL78bvDxNK+eUVbAN9V1dDScs9bGkEKCjkSP5omPapTks66WOcx1AEoHgmb6vD+mSsTc9PH3StzO2hlq/tb/nNj0mREiHBu88DcNR8gUxn6yeH1933VHYIEAiTo9iNL9DSQLTucT69vmzBXuDL5Yzuoeub6tAJUd7Ih6p3drxcLApOfWBDgMfShW5MSpH8AJTuRAxergSlsjSJkCSwdN0jf3jL
#ZsltPUKsQKh5JMhsqTE26rfadCzXI9xNl+Lg6SL10KZ3BdMnSm2G+PN4GtsPmq7IC/ds+8uvgFK//ubLaPCHDjsYx1PsjH//9GLrw9dbW18BOT87vWh3G+9pxu8qm1/kKmDdzeTvPIDNimtuiK3A5WHRByaB3NRkeewVAvFr4yz4q1z6bJ37Nw5YR/cf3NdPlAERe9rg+bWb9PmIpcj69YHhDDbaiU/cMI65TdcOuET7cWPEGMNHn5i5ixDZ80ce0CvgL7/BIdlbgbUN1O8Grh4t5sc0v6dYam2ZOdYofl6i7aHdGZrNmezUb8XC3DWkeGeRXuF9RM6Wb7h7GhNK/cF02vF0
#LWpzZ5PO0Rnqw63DQve5k77eHSt46hMv+U/jcH6IZ4R/BX8yC7UerRiLcBeTmkpIPP5uEnWLCMiHe9axILh2BAhbbzFlM6Rp+f+cW0l26HE6/WfeRWo+Bf8WFCxi/UN4qONKjHoqqiyot6cvOijKyc2RsCaJMvcAWULasLB1CqTZe2SjGaYwXMkP5gpoRdGwXiCXYBHjgjVlr1Z9APgcM7eqOdBQVCEKOTMfAM+oXRXm+Qj5zV6rFzE3zMvI5J/IMFFbeEBbw+oLPvtq2uNKRSNuIjDj9HReUl0N37QXmPj2klOlOCTXaVzIJuWE2JvCMJQyTvV+AzP9KM3CN7V7njuQQOaL
#dWNP6KfWnAhtiTUXtpIOH3m/dFHT8D5OA1xvg1HyC/TACBXWFh0l/thOmhCymfYIJiH9xT2eDgpWdK2kEd5dVWd+BCauomFz7p9Ix7zGNS0HgtS/gqg/lqCbQYm/Bwgbf/8K4m5e5CPJfv1MXpM79sIVJ+IFrlbDR00uniYkOMoHWPE4Yk/9GHfrxDXr+DBeHLeSOPwy5t5CAq26uNww8QvXTQ7UlgmTsPs0cpH6k5yhT3l642mZULJimyt1oJ/YXI6lLG/JWZHk7zMxPKWrlM3NEcFIfz4eiTnGYss871fCaDbFkiJpgX+xHz/0epxNj4GRKS/ub4e+94C93sQxFFljWpOf
#Upv5yccdT6WIl/EOcQZHsGBNVd1uc6jVFQ0hv5vxlekMW7oM/5PSN5Mzvh4mKgUam+JsuwhRLF7OdwSC0iR+gCjhgtki0dmbfgVzeumTC18h58vEScMdYb6WHS3eUVm6X7xDH8RLF3Jph3GZdu2FvV1Vf7WfyZ0CaKH+BpOU6091jnJbR2eaA6O6bkElcdVdxaaLqUH4tOl8QFNHM8idMZZoEB1d3QfOWZMwHUQXmc3FMp1NXUGV/JLGYRTtfVfDC3dfHYtq2Rgl8o8ymeVXaIY11IkJoourKy+sE1VsLDvTZ8Vq04RhdYrwpikdY1YKs4F6hukrWQ5SfqG1hRolPIxy8VIx
#+vqNDSkF+WP1Qah8kM95HmjqlZmOtx7M0kQF5ajxV1dJrUIHwuzaH4dKH78C/oQvoko9bFH9RdlCr6ifoPN+9Uiid5jcggqTTXJKiDw+evU16OvQGeRy+arI5z0cc4U2DtPuwCHaEs3YHMuLNerhoLNTiWW+lF+rdlmfget3vbRT6eJlDxVyw369VOFBGzRYUdM1WGGGGWiz9B943Z6UnWn/CBa9wktscWp1tNcfeOUGaBmrce4kGA1zEn1sJ0BVuq2czVGFPR9KbwlPywdMMwDxZ7JfmkihvnxvquahP71inflXzLZqTHid5ck0WulGcTJJu4nA2jYxAkfUd764WFq9iBdH
#C6vJs/z/j2JdtXLbFXTTsjgqgE1Uu6jw1RcPIyRNdGZX2lmhFHQpYG/zDSKVpp80HEpdN/+F5r1/7olaU9iMogIN0gQOrTJru57j4NfJ8B9Xeq5QKFQ+Q13hki64p4BylLae1JPuKHmTKyP8f0jWWZklV6vFY/wlHf0Rlm5QJCDRMOYiHajN2Fv3Yt9+gsWk/YoOKxddU2Zca7Q6L5SV2Grqppu4lFjRxBR5NileJmfLq0CSmftw9lIepZ8yFdR1kdiF+Afq1j2US2Tu3xM6G0+91x1pCGSjc/dthhESH2VXlcjxAzHe6IEn0ba2x6ATJ+3iSF7EvvOAW7S9HAf27/q/8DfJ
#8XpNOtQT4ypuCL+GGmUan0RCKtrq54hKeQcSGZahgdPpUtzDi7CsypV0JoGpJKJTwomobRaxhWK93kmiblSTmcAWYkGbJc6mMVBfocvyrEcEDMSop7fX4xAl946Ox7uH/Z3BEdv4IyrcCW00iRvXAa6BL3kCec9SLmzjBiz4m0FUAo0HOjDvdM0pc2O1oNKcyMww43RMt/W8l3RmU66UzlUete5Pg/r3CkHW3/g15eDg9J2wT2Y3BlOUy2gzdE1YRiPiGjSQ+tZBluLHjhBrAbVNYVIqx4Xb5rxSgwQ5V4gfY00d754DJnyrtbiDWyWToofWKgxOttdMfmIipU8dAcWEX1vS
#F0iDG2P0KrRCnN6NzNjcd7CBtmE6pxILaMr2hrNEKaJI2NYXz86PvR71apPRD7d4k/THGs0pHXKVHm05adB7tBO/sP34oV7jPVQytGI6+jqfE2kpCgQ3LbQOB3NkoeYGozRmftePzvyecmpOrgsAKleB1SFvjKh1orMhWwXtsnJ2V0+JcGlWzlbtvU6xDAWBTXT+kqeZtjyjgBVtx7fwnn0MWVaZai1NzloOPTK0TnD1AvNRm2LFkDYj4KzW8+EKok0xnRqFxjM8KtowOm3WkEDoXqTajIbFPseKj1aPTqaBeMsLw8iDomzkEEORhyyvjUBs64rStsIWlkHUKOW+yFO7XEtg
#WIuKNFWc4GQNH2vzmCbFoHzUqN6dfpTr39alZo3dyspA6FchHY0N1FUvT0JRZu23XoTGfqrKg8hTe1WVvqajjKfPCHlzACh2wShIycH4gICvQa6tR9OZbOsu3h8n3EiA0c0a1s4dYFY64e8koVpl9mqrut3IOxXcO01qtXIaaw7yXScsD7+8ujap0/h9ESeEf0jfS875ZwvNlG67xmALmv5GZfnhr7t/O0e+NT41kP/f//4fogdMcKMPVjFwj7nUpy1kDmsswQLrw5aEVqtAE3ufp1P6ExBqITPgUJM7V7fOVR7Vm+PFK733vvwA/dICDgWv9rGD9edlrk04MdrZ9KshXEss
#dlbAG4MAu2qSLPCizvxCTvGIqLPiQEEBagxu21Zc0JifJRSCSnT4DW0bZWuNcfQA0USZ+4KKCo5I/7p1W4ln/7HVs1cLxCydp/GLL55rWh94WMnQIgQVWKmWNXx38M3w3d6fDw7+8s1X795FSxoSDviWuitUp61Ke1koosH9BlUKXW1XOnM9qaFnUx8Y9h8wAG0963Oki1Z2TLJm+bueWFiPPqAQFCdEizaipcYvpz94WSYoCFvhFS0G06PK2ukIjfUieff5jkzeovnnilJ09hOXMb23wv6CbxyuuJ3d0sdypM2/xtntoK5rdR3hUCaUaNsDW620sGP6UexKRsNLu3x7Rdpr
#7GUJ2cGC+H/T5xJBoUyytEz/IZkmTTkjxFqL04yX7Hjr+FwDZRJ+XsKUIgeNVF+NVsklf/9Tl08ZTfuH/GW9TvsUfRnnpmhfC81Xrext2Puk526EDbPSAz+3l+8aIr5X2FZf7OViMp8SD4XNHOS3shgTi6RyaosCzzct2YDEMlVaZkrimdNw1aJnPgjY7pyeftbdwLW3tlvbpxvteLfg76D3592W6a37MuPTd4Jx/x77//RScX/fCBbz940NhyvBzP3XMrtCRf+qRPbdePksUiUi9ISYlB92Sz8PmJup98kyg+TEyitonpJsCD73+UmMy3y+yhUGZhfZJ/x7Idp1kX863n91
#9HZwuHtqy+aeamfTqfYv6Wtdp0bg2eHJOCA85uEtXoctju4WpkWbfZ2VISjkpocITsk2sxumsXAcWVLXwMvvrP2QL1A4r8IqVhdLbFSsRC/kidVx1yygmC9UpHzipfnkTv1+Wri9nD8imzfHJVfnB+rtHWpu54oj9dw/cRJsYYOr7T9OWbX9Ln614+OS/tymP3+BBcpg2n5w2l1gH/TUYlu3Xa9w1LyI+hP9ISqelkUGCgv65pL3RvR+ytEd/a1oV78t5WVsaZ+WR6hP6jM3R+dqbAaLu6KMsTZZWJDGMBpiO+0K8kXg8oAdHksuCrqAmfN/UEsDBBQAAAAIAAAAnF3xj9bA
#TgYAAIYQAAArAAAAU2NyaXB0cy9BcHBSZW1vdmFsL1Rlc3QtQXBwSW5XaW5nZXRMaXN0LnBzMdVXW28aORR+z69wFaRhWhgleVipVdrdLKEVUtKgQNXuBlqZwQPeDvbI9oSkSf77nnM8zAVIVyvtyyIFBV/O/fvO8enhAYNPNPrj49VwNBjRr2vhcqMs48yIRZ5yw8RdZoS1UivmltyxFXfxUsAJxXiWscE543h8vdSpYGtt5tGBl3veH/WuB8Px4OojLYz0SrCYO57qBVyDS0YwrdJ7lnHjmE5ASsbj73whmOIr0WE2j5coPXifymymuZkHLNGGpFVrUbUbsUu0TqpFzR7L
#Eqng2y21BaHrpYSN4FLGRluduOgz7Oq1HQuzkoqnAYmfa3BR6cLdnxwfGnErxTrYeD08uz677I/71+wsywZzWhwvxSZWThcS2yJaRD8zI9yVCEcWwl3omKeF5HNdM5KD1c6JOeqZCQgUaIXdpTC40WGksVLYn0OgpdpaiT5A6M8g39ZtDLj6NB5+Gvv6GN1bJ1bRWNy56NpXSL8sEItL4i46OHx3kOQqdlg0H4TrUiiGHIwzij2QIMg5X7VvrDPg1LRFJzrsxq4luDJtNVwNvSGtrJDwlgXtX09f3PDuj7Pun0fd19MwYK/YjUHt0zdv+jbmmWh7oSHswPHmaZInE9ZuKmJd
#rubM34t6WjkulW0HURCG7KHS/4oMeDGJQO2Tt80QbioTlFi3N+c7LBgsFKSjx7EAe3kKZ8VA3XIjuXJBeABCTvehsbcU8XcLJSsoizXIZZngxmL6EDTGQtbX5AksWYBYCgtpLYfbYBwb6TEs7nhcFtAC/XWAFMEiiEZmdCaMuwcAGRDFPi+FJwESkXCZWgApGEKEgLcQ1sQSEFZIPMj9Djt5hrBFo8FiBxygsGgRleQASbM6N3Ed85ejwZfJaZ0Q3gUdkuMqOO1QD4oqzCwPxUUiPUA6NRNmAgSmqV5DtGb3JVq0EnjfoDmaRJJPQRMpwS5JoMnPwunb6a0wCJN3gbcTg5UY
#vQK7vPcVI3qSnfvspPdox34b/oGsyIRzcbuHnniDnuRcKCcTCd4DRfmcUrB3eKqnM5lqt4+fBpvSuwB3afMM0msMv0d2H456uXV6dTX7S0DJkedIDh6B5V0An20yyFhYTyGqACtIb7AI/Yufkk7IuU61rknnzXTa2rWxYBdkgy4GsXkEgV+Au5Xw1IoN4g/ZR21WPJU/BIaM3PQ0hbgDjvqtvSVpc69fgxwhi7UTDt/IPUClsbQirAiKUIzUVJax9y4sQlBjn5YzuaDF0sYrrKYU2Y3KrZABFTcDYNmU26W3WZb0/HaXsb1C1m32H08CQGsc21kL6sfcI57J4rp15AZtkx+p
#/A799+XkZVDQbbXlY1IZU5ey10/va83jRqr+Ba9ia67xll1q44QCBMY6T+dIFEgoC3kriIOfo9WrdA7yCiEF3O1GGuRB+ckH6iUBFjo+OQL5ab5CboJICPgDNSugcrckck5htAHuiBpjREVeJkee17lDVzznGbGCBOMERFOVwMmHxOEmVKOftKSzYMj/jRSeHUd+19ABuIp8ZVTBeCZaz9HLaJP1Qvv8v2eZfXjZ5ptSIAAB4Fiq2+CkASxPWXIe9SHTnyHR5Ux1Ey+5mR7dnRyd/ELzC4JfqlwUiKk04PVRPvP32kcdWrgQagFl02XHhemeUCB5uYIitzHOl8IP1qIxuFNT
#h7kSuiEUWYdKm7MPn+qtWGlKDh6PmkQhSx4IvlJDnUQvvz1OJpOHYMuJmlUXyClyf6vo+JbKSxrEkiiZsD5MJMA5BA3CSVT3miV5mlYSvEsjhzGAn1XP9hVcYq1wnvjFg5pl+QwI0g/lRdv2sPTqaUapVLdoz1I7OQq3I1WbUScQHU+nBVmD4CKMk8nj1/brG5h8Yf6dPhwfPz1+GVY/T57CVrDNtC0cp0Zk11uvje8fircm8QhH8ScgLmiUO5u011RTc6+cnS/9CxMd7NQMCdkje69NH+DTLegCZvJv0QDK8Y49hVsNoYk2H2JEm9e44y88YdwOFPzhsHHykCHKMG/0zkxF
#4pAdY70CmhCbYqs6yhpm1BgY2sjF0tVqDDp9Iu+oFovuQn2lrqrCN1lH6d3FO6b+GXiXpYL3S0SnriiScqWqm4hC7QXTLXiTjSgYPXJQWq0gRVdmjo/U6lkT1uckIuGnrXw806D/BlBLAwQUAAAACAAAAJxd59SLP3UBAAB5AgAANAAAAFNjcmlwdHMvQXBwUmVtb3ZhbC9UZXN0LUNocm9taXVtVW5pbnN0YWxsU3VjY2Vzcy5wczFlUT1PwzAU3PMrTipDK4WoZUNCSKVk6EAbNenA6CYvxCKxgz9UEOK/8+IQqIQ3P5/v3t3dzSLwSfLn3T7Lt3m4bRoqXy3ODbmGDIQC
#vUuHUlcEXYOHDDG6k76DV1JZJ9qWgR0JZflZuIARfY+zsBeQKolGucc03xy2WbHd78IgrV4YrypsdC9b7eAtMYe8/GwSbB0MOW9YZXWLWvNusL4sydrat3/YQHVzOzhQgV/wP34xDkxp6M1Lw8tgCdFazca8cha86g9ZwntUFK7NML5ZYl4LyQYWI/UK81KokgZPi1HBEAaIZ6HJZbY+rJ/SIj0g5fwGyjAvOJt/gV74jAdJAeW7E4fKJh29u2C+4Qel4T56inGiUgwxCXTSWqleAl9QOGvfVtBDe2fJEIbqjrCcFtsfi+xYjGXnH9ZRlzxo3XJ9STS7j2qvSie1QsGhXU9V
#H6cN8zEkfIb/vTCim19NDhejxFgTfse4lgrLmGuLuZjoK/oGUEsDBBQAAAAIAAAAnF0VJyQfIAIAAI4EAAAiAAAAU2NyaXB0cy9DTEkvU2hvdy1DbGlBcHBSZW1vdmFsLnBzMZ1TTW8TMRC951eMtpE2EdlIiBsSiGpFaUXVVkmriKNZTxKD13b8kVBB/nvH9ma1hfZCDqt4/ObNm5nnM1hu9cGB3yLU11fAjAGLrd4zCS2qAExxMFa3xmdQcGjBa3AosfFw2IpmG7NcDKZMnI/WQTVeaJXIq1qKc2MWHevvEdBvZYXHeHOJjBNjQQjoIMVoALkN3gQPxUe4NaiE2iSJuXqs
#sNa2nc/nXc7YogvSw4dcmUiXJ+RKKK4PGSbWMDlBK9zB2NuA005a4qEitQ4qMn2afEFfPSixC0iEV9zB2DVWGP8+kyOnsJvOU0JP8Vz+Nx1gy/bYKUc+KDGeJD39OSp6S2qgpFAJR0DpsDs6Ok9j0/2W4v9xknhhBSouH++Z3aB/oEXdsBanRS/pnPPqjlkKehp5mcYdW3Lla5B0Sdpe6BeqH1ooKGfldNSnn8EyGEOTdZ1p4qiXQiK1ZXraA6Nr5hzyPjFOoFKahpHRw2X8O83iP+/ukjKizx7Odk227teSrEwjzU3U94vrN3XE7oLwyWdD9gWZt7rUzsMfoBrVTZDyhfKv
#2fyEOj4bYHQJWyeJJKzRai1sy6KFZ+A0BZmHhqkGpYzP4SeiyU+TJO+FDo6a8Z6uXM8aOavlMHpM32ysvyyb+in6d5O21dVDPgOl84ySm78jqm6MvIDqQlvcWDIxr7WkIS4GG14x4SPgKz7mNVSffwlfa47wrpN0fAJQSwMEFAAAAAgAAACcXSW6LZyUAgAAyAYAADQAAABTY3JpcHRzL0NMSS9TaG93LUNsaURlZmF1bHRNb2RlQXBwUmVtb3ZhbE9wdGlvbnMucHMxlVRNb9pAEL3zK0YEySBhUugtUg4VNB9qSKOQKOpx4x3DKutdd3cdalX57531GoINoQoHhJmZN2/e
#m/EJLFZ6bcGtEKY318AxZYV0kGmOwPIcDGb6lUnQuRNa2RHcaJ1bKJQTEhhQSPA6CMKCRYmJQz7qpIVKqn99g3gqxSxAzwn5W57fB9yfARb+doA+T0Y49LlXyDgaiOoa8EVRZyfnSlsH3TuJzCIo7fAMHmiEDf1Aw3fXqR/DglCJLDhamIvEaKtTBw/IMjuERa6dSMvhTmThRPJSwi3hWmCKkxwGR7CoUDfTTsBpkudV4LrKSVZMLZGUJBmksG7UhfiC6pZGF4pPtdQGZsy8XBpW7k3SDcPNdK1EO17rdHYA8xdKqdcHq6CvBlAp7UUCxrnwMGSn1+SzWOMtljsm9WdhJwOY
#M1UwKcsaDNYrkayCb5XGvun/YXuBHS2XvVZ54eCc+DJeN6rNa2nwjg8pIfb6l+jiCyNQcVk+MLNE92jR3LIMB6Tm6fh0Mqi98p8T2gncbvgcVVEbtc0QKfR7qpASYvy9R3GwY3dbmUfFniUGgozTipW0xFQz9FaGZbOwRoOQ0bEckOceeROcCeeTfmB5Z9BaiL//EW7qL328TXxrDEeDVW+Bd5NJpcwPVZAqgMpR/+39f21O3bbDCxBNovbMPeLiF+k86Ej5i023J6E4GdxIr6Drklgh9JwpsI0Z6HvnIGEqoT3xLOlBaku/GiMNN5fb5mt1tegZuQprQQ4+I1iiqIAtmVB7
#DZv3fCw63XIiJlIkrJJvh1EeXmzOlKHXB+7uNTlwAlESNdLeGk8fbl+30ywI33SYtJIHrCUjIhVB7F+Eh6NfjkbHR6O0NGFWg64wai+r8/YPUEsDBBQAAAAIAAAAnF3N+Ke+1wIAAHAHAAAqAAAAU2NyaXB0cy9DTEkvU2hvdy1DbGlEZWZhdWx0TW9kZU9wdGlvbnMucHMxtVVtb9owEP7OrzhRpBCpoS8fO01TR9sVrVURTN2+TSa5gNvE9myHgir++85xCBBKq32YJYjiu3vuudccwXgmX6B/N4AEU1ZkFnKZIEhluRQGUqlBYy7nXEyBKWWOgW4MWvplGDsl4CmMCnHl
#zY2Tb73ecYugmGY5WtTwwgy9GYNJKy2Et3cMon7GK5N78v9QuX9tAR1y0O1sYYbVvTudkWOHl0RtIFRh4TMEZ0EpXpX/mBlsAjhSH4GcBtA4DdD37d8IisSlHsuq8Fo1gCfYAInwDwTnAURMJCQ2sebKXozLvGPi9HqxFJZxYbrBPY+1NDK1vV8TufhG6X6Yo87YMgghopL8qznVuwYIPYXWJhWdLoyQJdGtNMRzqGWuLLSvuGGTDMF5h69MAxcWp5qVVXYIUxKcEBFEQV0VS52Qmy/wY8YNsMxIMFYqA7mJpiUD6RmUtv4SJwSrpCpIrbs8EWEbQp8oF+jrFkUiWfFxdIjN
#YENmXaSO1QV+qo1WVYXLx09NTeIqeEuBUucGVSXBlTLwOlYvt3wegU+umxM/NCyrB2nCqOeB8lAYdIkhArWheeE2nu13QDMgauzGjTuXSRIN6wELNhjBR6qlUh3Yrvpq1/P5//D8Zk9D9CS5gOA4CFt7MOWcvF/WZtIOMKhArh5H+2QPq+/73LdeHcjjahPOIFdS22iM1lKXU8gpz3DI7Kwe06oma42btTzChSpT9YjauLFqn/VO21ubKWaulTYp8G18rTXtgPYNI5wErIRMssStce8/pQGGhsvekyF4R+wCOr/bG0DGbXQj9XdcDjUaIn+94LbvPhpn2/ND0/DMFcQzJqYI
#pshzpv0k09ZJuc79WlB+d1Bhx+RK2Le/FevaR0Ja6HjNcC/KIQq3UPqlS9MQHpzkXc5sjsBS597OcIfqMdCCsjNmKccixixzn8RnRGpZp6o0zrksTJ3VEtHh1XVurVp/AVBLAwQUAAAACAAAAJxdnVXmuTkBAABVAgAAKAAAAFNjcmlwdHMvQ0xJL1Nob3ctQ2xpTGFzdFVzZWRTZXR0aW5ncy5wczGNUU1rwzAMvedXiLTQDZayXnsNLSvroBC2HYexlcZbYhtZ2RpG//vsJGtLT9XBBn2896Q3gaKyPx64Qsi3G6iFZ2g9KvDIrM3eQ0m2gW3Iv4Z0MWbnn94aKHWND6C0
#d7XoPDg0KhRBVsLs0YMwClyYdjwQBFwCtiCcq7uYaeZJ2RrJOmBFHVle62sm+E0gxDtpxlh/QqECzCxvPQdhL1bhLOlbmLqxOcamcZY4O8FkUexOcAVTL0k7Xhbi+0yz/q9meHAoGdUbko/C0sX8Me1hj/0rBcvqgmhQtiKyBOlaBBwVl6ytuP2IS5h+pGdEoTlbW3rGbkfog/bVQXMeNoXFKKT/dAl30yKMG76/EDSB4ku70QXwbdOIcJlohrSm1NSI/uCDM6cpQm7JXMIPi+0GU/PB0xu8OCZ/UEsDBBQAAAAIAAAAnF2ee92XNgIAAA0FAAAjAAAAU2NyaXB0cy9DTEkv
#U2hvdy1DbGlNZW51T3B0aW9ucy5wczGdU01v2zAMvedXEG4wx0DdIsmtQA9DuqLDGjRbNuysWXQsVJY8feQDRf/7KCtOk9QYhvlg2BLJ9/geeQHLSm8suAph9vgZalQedOOEVhaY4tAYXTcuBniLBpwGixILB1rhFTxq3VjwygkJDNZMCr7PB2H3kcivBqVXRXsa8PKZFHNCetoDvQyAnjsNL9B+hWc41xyXbT7FzNFatkK4hWQhkVnsSDDVwY3G15MsgcGhwk8jHAaoB2ScmKcBMj2/f9DWQTIaZ3CHJfPSQU3AN/DVi+JZ7oA1Db1D+wYLXZNAHDkUFVMrtEl/sUkGH5uG
#EmpNiuwLxl7gQzzGUNhewka4SnsCZc9CrUATkHmrfih/AU+KaFgSj7iQsp3GJSzZGvkSnaN8C6WQCLgV1tlDMgWNvqN1+YK5Coa2MKJxNyd595QWbrO9F71tTbMzVXbaG5CMLmk0OFkSiyUnJU5+/svV62nwtSvx2u9gvxVHErbQBPWNpiHe9pI51nxh6CzYgsqRLQadNzSuSBtBI4FbdwmKHAsRjEhLshqZCstCv8FJDEugNAjVeNfuUxikdsk22ksOktYHSm1wjebEr6HyVC7H35Hl33z5odgvMp0W01BrhLKLeIFcN0qwCWRq2oME8nvCWxntFZ9pqQ0pwk+LM+FC0Bfc
#tQpA/mkr3CzIN+6zIfAdRXkD4XSaZpCHZnNS599H77zHzrBWiiPct/emCtPeQSuEdJxG5KOjyfsjIhjZR0fj1eD1D1BLAwQUAAAACAAAAJxd0EkwooIBAADRAgAAIgAAAFNjcmlwdHMvQ0xJL1Nob3ctQ29uc29sZVdpbmRvdy5wczGFkm9LI0EMxt/3U4RasAW30POVPQTFihT0EK3ni+M4ZmdSd3A2WTJZ6h/87s7utrYicnmxw2aG35M8yR7cYFQWjKAFgmWKHBBWnhyvDiBHa+qIcIE6ruIEohrR7mm04iuF0pMv/Qs6WBVI4BW4QuqeXNzNe8uarHomuC14lZ11/PsW
#D689SLEHpwQowgIFStLmOjhAcrsyOS5TkQ3eGmrKVE91+ic4u5xDyQ5blsrzmtrEYNPOMZw6ly2eK4TslykxVsYipComkxnmgY12efhcX3ZtYlwUUkN2hWWOMsNlardt52T/Q6aJP7MQ5mXFosP+IwphOPwxdiH0R3+hqvPgbeOdpgOfNN3DnPRapTH2k+Zw9PNbbhqE/IeaM4fW6TVtrbIZp6fkH5elIZd09k+2Tkm3Bcmpo22S6hBSZmPjdLpD3ia/tnDwwRu1sLf2a43aYmc69+IVs98oOacN69+RydOolGFTy9eFnMJgOPg3Pn+yWDVTGF9hjOYBR/21zlvvHVBLAwQU
#AAAACAAAAJxdWLdikJwBAAC8AgAAIAAAAFNjcmlwdHMvQ0xJL1dhaXQtRm9yS2V5UHJlc3MucHMxbVLBahsxEL3vVwyxDzZkl5xDWgiuS0Joa7wBU0IOina2FpY1QhqxXYz/PSNt4x5anaSZN/PevNHdrAI5Tfvz+49N+9iW104ZjtBTgBQxgNIHR4PF7hce0fE18B4d4O8MkitEHYznppo6be6399/Wz+strAWxog5LfBNIY4ylDLREgQkCcgoOVM//0jTwBXuVbCYhuGmq2eeqT06zIVcU1l8pPOG4CbntqZB4FdRxUa75vBjHr/MPGfAJbkpqOSmdQZu8L9U+0NEzmB5a
#Y4V7aoRZ1aAkrWLErhQJZFE7YphPyOUf5qnhSlmLIYJWDjoTtQodiItaeZkTi1mU2CfxMBIMwTAKLqBmO+YpM0CTi2Tx0nWXUfUDRYarq/9GJweUG+GApU32uGmav+i5S9bK/C/tGBmPzWrieL293aLqxMTFsmDPH87sDO9FKSjgoNy0YNGc9B7Ej0GyUO/2ih/7/BtM/geBhiyiKzUjvFnSBzCyXBk/uwIDJdtlazTaMmmWWfgy/gQtk6+fL3RwFiwL4UlkZVTeI1y2WZ2rd1BLAwQUAAAACAAAAJxdItdFjdcAAABLAgAAHwAAAFNjcmlwdHMvQ0xJL1dyaXRlLUNsaUhl
#YWRlci5wczG9UD1rAzEM3e9XCOcGe3Aha6DTFRoIlEBaMruJjgh89iErQwj57611R1vapUurQdIzeh94AVumJAXkhHDCcESGPrPCcmAapenP6SCUE+yZBH0XaT3dXRt4rzFwGMDqXqsVkogKXaOj7c8xPtdXuAcDe0rL5QO+xhwEduoBfqaZiUE92HayX22rfrnrcpJAqWzwYs3uUkbG0Tg3h/hp8wXZ+RyGfERnlHDTjrHgrxReCvIKWvuI4uv+FAZ0H1I6uoiB/ToXUTh9VoVg/N+V+W72mfp/Y9yaN1BLAwQUAAAACAAAAJxdv5BXq3oFAADQDgAAJAAAAFNjcmlwdHMv
#Q0xJL1dyaXRlLVBlbmRpbmdDaGFuZ2VzLnBzMZ1XbW8aORD+zq8YESSCmkWXr+n1dDmS9qKrEhQ4RVVVVWZ3CC7G3theKGr57zdj7y67gbbX8iEJ9njmmZlnXvL7SQfoM5y8u70bT24m4Rt/xlZq70CAK1YrYbdg5iCUghx1JvUjpAuhH9GBN+AXCKnRziiEubHhe+HQ8p3FtcTNsBOtXF1PRvc34+nN3W1t6MajFZ40mTU9QfqxBW10Qhq9NWRQWLFCEgKpoedSK3N/MeZDQqczwJVknLW+RbESOrEoMjEjQErqiApFuihRE0LhYSPJnRmCyHMlMRvC64i91tS/xxWBusxz
#12/AYPcs3wgFLjU5Bhh8qqTzHCcv7COJZqwaND1ztU5hETLpciW2dC81wyPLKHxBN0rMULkgZJHiuSaZuTWrqJ2gF4LQp8ILZR4dbBaoQayFVOzqy9qIIXG7kQ4jVrFpoGc4IB0niPBxgueU1plIl2WS+DPdoFi6GCa/IOkHqTOzcTArpMogM5QubTxxI8+N9QGwwjk5X/ghcMCqtwgOFaYUjFq5j8pDCGNqmFdMmOg5R5GwGc3PpQWz0TGLUtOFyDjCG+kXrfw0wF/O2c+c+ctEDRhKDvPf80KnXpL2XJBNCgSJqT1ncwq8ayTsWpO2M3iU61LZitINJvhdaOm3e5YHHqRC
#p6hgLQWMvFUvRsNa1QOni1MTEkDxWwSVJjBwexaRBn4DfmZSlw4POyd/dGrYD1Z6TMaxDEdlFX4JRk7gRq/NEpNLpaobt5ScjZ9L6Bk4QwkVa4weU1oh4PbGBEu9tLAWtf8rPH8Fb9Ano3hUag43UbZUitlN5kj2z9N2FQ//wa2Drxwei8nd7BPRBb7AFJ1PysKYVBrudLRYXdQNofzu3vc+foAkCrVB7gadMkgTLgFbqFi4HGpqXxlyNYRWtsB0CSV7KczMN3Lq/PwKZ8oIP8zdedAk53CacNRO2y4euNL7CAnxtx87ScJWK9yj2OXKfsbauO8Jyjy/2g0GZWpjICmX+U+G
#sQ3t0ECtnb1pWGgaDuQNtHsQVjNpuxMWbM0BphaXb4NGVRUT36itO2ZvjCUT5AJ6TXuQfDLU4Ptn0B90a8u7Ttv+XeFz4mJ3GtgYzTVHUaik4f79g5BEImMpNmMubEiuKd0jznbM4S6Soq29me04JlZiGZvp3ChlNg3HL7qdmgzthLzvj2gKebwnIhuLY3LP9z8049q2mlBAuI6mVminRCj2hIDDMT1UARKJ1f23PDLo6wRje+hXlVCFsfSQ+myYgKe9ehbchlGg2xRp4mv69IyoexK11D1nDYtJXWAjofWfJ3HHaMymDKMx8qOWctTqD2E/t1OWVvvwKIA2q8LbY+H9NU3N
#heFQQ4/Y6d7yjsANU4e1J7kszzoH4iH61ZPhyNCgggSf4LfnzlefSKe/DRno3hqg/USGFYQWBa6WahCHkVsuMF3g6sBHS9qzkVF08w6Z4d8xUPG1e1TmaJhiqA6OTmDaGM7EY7MJ0z/2YXF0jfje+nA04lW35NL6V8ungvPDh/GE3k14icvK06T8vU9WNWvCaatUBt/MGd0+y1gdmGOB4CdMa0ZaYf7K++g1ley+lx90h6row8YVegWPmtgZXltJw0ttQ5XvDkw+7z2RutyTm/AHdHDcp3P2qU/HfdgBLa1YfiXm7wYhLbGbVTCmYSfmcIf6vThkT4O+p/uANMbCIVevhF2+
#sWL7K8Wa4VwUyh+rU7LreNF+dRjxEON2B/1xJ/5h8CuLh0H5gSO7ZovvVZVU4uZCIWbcx1KflJffpHNjjEVRzvAB0vKue3xydv/nWRzGqH38LxE/Y1p4bG7AplzFYTS9f/tixFJPhfTDYTnd72kxjmT5CqQ1uS2U6uw6/wFQSwMEFAAAAAgAAACcXaMqO1yRAQAAVAMAADQAAABTY3JpcHRzL0ZlYXR1cmVzL0JhY2t1cC1SZWdpc3RyeUZlYXR1cmVTZWxlY3Rpb24ucHMxjVLRbuIwEHzPV6xUpMJDoj4jeio9haoqBQTVcSeEKmM2xMXYkb25u6jtv59xiCk6UdVPsXdn
#ZncmvYsI3Elmv0bjyex+5m/7M0UqjbLQIlMiZNoAA6VVrEopIUPmqgh/BOX+FXcFVQ6zEZZM9YPJEi0EzEoytQ3VB6ySqFad9Kf9x/QpncKgZgzyTzkGlTVmQgkSWgFp4DnybUOQ/uw/TobpEYaW4kbolvEtrg/MEDcfLcuNKKh7uNvFZarYSuKo3A01314uo4tvUVYq7hU/YXz1sgUzbNduHR479WDGuwetIM7UGkJTcmpU8l2XiiDeEFxBrE3YJlaaYOEahdosu917O3Lmj808F4SzgnFsN8X/mJ3JnU70HkW9cwEPhCQ01kUkHQJ01vht9y5Tru0hX+a2qUkhExL3seLf
#QgouSFYuHC6ZwfWx6Xe91LmIbZigr4AZw6oP2qBXL8jJj5D5AZOTNO7wTBj2JI0gsaj5FsvgkIVruGl3fMdpWDftY88bzHM0GI89HF6/9mM9w/ve839QSwMEFAAAAAgAAACcXb5S3yIRDQAANjMAADMAAABTY3JpcHRzL0ZlYXR1cmVzL0JhY2t1cC1SZWdpc3RyeVNuYXBzaG90Q2FwdHVyZS5wczHtWm1z2zYS/p5fgXE0J2lqcm6aTj84SSeOI6duY8tnOc3d+DwdioIt1hShAqRVNfV/v128g4RkxXfTuw/HyXgiEljs+z4L4NXzZwSedPKPs/H55GQif+HztinKmSCc
#3hai5muSZ8u64ZQsy6wS5IZxImhJ85rOSLZclmuSVTPSVDNGsrwuWCXSZ4ryu9Hk6OLk/PJkfGaJX3Ka1YLQLJ+TC73CT1nZUHhX4WqZIBmZ0Fq+JGxJeYZE5brIQVVUt6kld0im8O7OkvqRrom4K5aC1HOq2bspSkpWc/zLaZ0VSEF+ntG8zDidWWr3kpGUHLHFtKiAJbu8INO108gyq+dkVdRz1tRkxYtaUmSSqBlklHB+eHF4OrocXYBQSmuG12PQBOhV2OXNCyQlWd+Xi1g+HQOK0X3QvC8jaGjK6nl35Y9gnMdXXc2ZoMqQSE6QJWf3xQzUOJsVqISs9BUCTGrPiCwo
#6GQtlpwuYdljJGaXU1oQRH/3+BfSkThdZGA+K3PecA6ekTSCcql4XNlSU2a8yZqyRvGrbAFT1FDOkKjhbfT3w9PzDyM78T2tE6OSt1l+1yyPlDDn0suTTcYibwY9kfNiWR+YV1f9UZVNS3rWLD6w/K5/PXz2/LtnN00lo+GxlT5LlpYZzxYDy90Vm/4Cy19dX/c2MvIaWBnux6bEzN0ZLsC18jkMjptqqPTWw5A7zZY4/fODegeRKMN30LtRxElRkY18DrWE+Dwn4wqMjUbLszor2a2xM8SXVA0pWa78KyVn9B7seMuzqiaimdacShe/gxCfwWJSuby4nYMzzSl6oVnGMSjj
#BNlDI2iOWlnHvCZWmgRUAv/498U9PYjox5dI5qDZzBoYbTq2OSs519qzakzcx8HV+eSoETVbjKXlrt+EZPGxoy/XSwo26JvE2H9JINWdYx56TZSYKf56SeTnM4gD9wF/BaQfhvantik+xQ3wBEJAMrs+ODgRZ01ZjvmneVHTyTLLqf1oNJV6WXcIWiE5qyAVgsYfLNEeV1rTrPrBYF4fM25skPh5PLaMNE7LHjEbBUIlFavJ4JKKOpFs+DwN29as55ytyN5HGdKY5G6Kysu8MtFiLVL+ekB6g6g6wPn8VfZiCnd+6soc+OqbgdYSzh67hJv4qtwqgxXaEU61u2ww07/hx24N
#T0ZP0ni6iOUoX4yW31xQwcp72kqkSMQO6gTy7o69VZlGW5tC5ou8q4flFUzxjqoiggp87cg8Lfw+KpqdxfB5bFKYF4JftAQ48AUUu9S+JLAs7gijK6Kv/0eWlhTQbMNRqojcCkxjpGnCqap3bYF2KEKmykiSssp0hpxUednM6KSZgjIQa1xNGSuv9ZTwa2eyhkOHZalLcmt6+3uHAHxhq3cICSiWiNb08Gtnsq2XCiLpSe7tcEOEPGiYBLawUG+zneMob56JeY3hcN3TfuABtJZheuPAGQw+A7CsZHbfjUOml+wDW1F+Ut1nvAAUNVCyOB/Wi6ZH4LbQFwmYONAUA883A6/0
#x2vU8XbHMU7T4SoY1fGb3k0GWScYE3GPyKiOD0TGBKY+o6tEsQ6oai1qugA1lIhhJfp8TyvKizz9HkwEoMskvT5UEj16It9AqwhWpRxS9pjPCuiRTm4riMKjTNBhPGxlRCKHba3KrwqXQwQ7zQUo0LdL3wrcb9cZXCPtqrfmDY0MjOl4w9CuooOBLkAcVt2YQ6Nrx6pYr4JiiGvJGc6OKUScq4tOY3bE9uj1dPg/zulDkGd2QEPxhHOOv0FaPjiFXjurGV8Pr12YH3vAySSYxgNqOrsaKY63QIrdIE2b+rAFAaWYM6TbwoEaPnrgD/4nu542SUtOV8sfWFFpoKb7eBgstx9M
#9Q8XDSLXfNxRIb4yHgOgHcKBLjTz0rt8jiRlnZBOxrI4yxXwPxeMQT++O+3IuAja2FV/PhXfd/0OcFJlSzFntYAWUPnwo9shwd6J3NPwvRXVEQyBnN5UNUnor+SvEZnNdGNfoRmaSMmAvpuhWJJhLYYOadopPjf4OCgm071BYp2k4RH4KuyPQXNGQSQx3b7KK8rn2/noYEMyT7zC92bQzkxDkoR14iBaPJIw8R8MNMiKFIXo7oLVuBN42PZk41EyTYkAlvR1g98HdqE/2DYS9276MQ8HIMTuaPKpqOcfWDajM+VzuM9DEmXytyXL7zp+kBzy22YByFADhjehkw0jYfKXDpFg
#ShAS2/h6Sh6/UsqZoizXPU8why57LYlee6nFZP4647e0Rm3q7aSdTdTCKHJ7tq+VhH9bnWWL5gkkM2PFiGY9bV1aDpUNL0OO2xKENvZ/tA3cUs/GBOaH6NMspSuHDm8P/qvo2gh+99s0MDm2eplhh9wGvN0Ztw1ND20t1I1OxmXymyzLwmlGZSh5UNLzkb+DVMF832PsRoFolkvGa//gQxKEXGr3BzTtvbBMQ+VTfPvGutBvkzk4i3KQgIcUnajNpJqzK3tIOWBvEFliGDIrpDFMvxQOV4ZS4+6UITRH2BRU6vPAI7GvLeU6PQVIsQAihXA3XvpLwnBPXh3uQfEGD6VkUQiB
#Z1rmnKmSW/HySG0qaJVTwm7kz9WclRS35FOP7DmQofzeDRYUw6KmsI5gBPoFgVoD4sVMtcc5HmQ19Zzx4ndK6GJZrxOUNy9pVjVLR9xUkXizGWsxR7+BPtE/lUG37AaMeXGLDVy5PkS+62gTZMPQ23Uxj3ObVj2M9An4tM4ppEvKXSo/kP8gE3Ay06oC8C1+bWh0q888bz6TYP8ff7x0elAO8pL8iNtvOu+/JO+yOjO/WrtX5um+Dd+EHYzLMT4qChphjJhOkR5ASQFnC3LsJXNAKDghQB9JjoHlcz/RxJDRVlDk67sDhsLfpiJJ+ylv8SsZRsJRyQS1wBJkfbXppF2Ligef
#eLJauUSCghUVngObgzGDJrYdrmshgR4YUcUu8Y/r1XEYHpJCTHOaMz4TNtbDUcLVBHUqmzdcQPIq7X0AgYdyd2ji1VyyDn6JcZ2SS8yQAsMhc6/1aEsVQh5DZYon5tksDY5Mt7vAk1pbj9T+rpNcX6c97L9UnoOye+8SkJfkt21NbE4znlLS93q3RvI3GHZPLvTCX+HKbQPJmRujNDi/c+eTjp1ufsC/LZT4H8yWPWqS4VYdkCTX8DbKq1W+ohbdDfpTlOZUZp4NRzc+O/H60Skc0VGtWhId45eX6AC/4jxSWbq7YT506gRDK2NHfUhN3RwLE/s9Ggz5vChnGhr7M7uoDEmE
#qMw8LXRmSMb8qHN2hjnTVQuVWkm/F4ohveSfHh99fQ0qx0tYmPO71QWSNzUvV5kgmKPlcEjsey2jBD/DYh4qSuOzx7fBTKKVtwl8Gz1olyZ7dowv2F4EnFjviAbfNlRhjetBCydHBFwgSuwCB3y7LUi78KHjXgGW6FKJngY6cgYWGynsBxe/Ab51New+PGjzCpLwDvF2BTete2sG2ECPUEAL8Lv06S9AOaa9UHf8FMk7zDYIVCrGF0hUwhPTn80w1dTrJVXXF3+YeNQsFxJ5mEt99LclUMMQodV9wVmFmwGJ8l17TfBi9P7ns/HZiLTUlXEENb9INLUd2LRLwJ8HbWSHMsJG
#S51jDWK456egCgQIxKT3WPnEb15V9jKzm4op7+q0yDkT7KZOPxXVi6/TQC04DNLEGatopP22um/diZTKx6TlrO/uE6R4aep1NE32ZemDb5btftimKz/bILEn7b6qaPuPSDeWdxkECPiOnbF6JP1t5HzNO3sOM2vPevjsJ82SPTK06m3XkOcyrUMzLV06Z4tFBi0GXQrVa8vIwSagpAkk4wUpZX7Aq7icZ2toFqBuwAoYb3qxFWvKGWHwhq8KeW2Us7JMg1UHOxn4LaRBjlWvXRClNPh+H6q7qwDwSxvjD3LM+AjqucF7n8kV5Jbr3s/kASc8PIGb06asCxUST2Dpqau++wSt
#GNK9elvUOknIM+VL9vGkql98PWh/AM97u64BnKDEL76+1uvv4zHHUzj423YOvv1mOwfffrOFA3NBN1BnRT112oyjDGsVq7cjIiUP/+YZeqIXGnK2viq5aSl9JxK4x4GDYYrVMcQY/Vc477u+f41RzgJ3+8BuQ+KBW7iZkpbLeSQpBLmS0XSNA+3rXxjAz/5+3/OmtjLaqe84Aww3QxRoU0G7wj415UnUDm9sIumTi2yFijIv8f/ypZxk3irF9FNyUlWUjzhnXG5+/pyOfsupTHXpKRUiu23tfnZBi+lAwtqDzwbUYiqR5TmFgqprmh1km40wee4AY9TNs6lGG/7VcqKOF8AU
#07UPcrTityCYCym1IPpoBA8ozjVNtJw+R9nHa/T84BXu13wnP2QVApOyyItacuLKPXw8Uhfl/Tk2PaeP3EhXByf+JbvPrmh/6YmPtmm/K10/qKj2pN2dMBnXl/f0zPvhbgeEG4/99qRKOsvF/HDPV2JkxsOzfwFQSwMEFAAAAAgAAACcXROqi1gjBgAAmBQAACkAAABTY3JpcHRzL0ZlYXR1cmVzL0JhY2t1cC1SZWdpc3RyeVN0YXRlLnBzMcVYW2/bNhR+z68gUheytspoB+zFaIc5TrK4bWzDchYUqREwEm2rkUWNpNIaXf77Di+iRElJ1m5A/WRLh9+5f+fQr58dIPgM
#wg/T2TychOqX/IwZwYJwhJFIdoQLvMtJjN6Gsym6wdFtkSO6RoxsEi7YHsF7QdCaMsRJSiIBoms4XzDCBwdaw/FJOF5M5svJbGqVLAin6R1osadwFqMii6k9jtaM7pDYEpQzepfEIHNL9vwFinCuBeBdwiyka9ILBcjxnZaDt7xIhdRAGHr+fjYevR/N58ej5ej5x8ske/XqmNykFIuPR8pHML4yFbRlGmWdpGAOFltEM8SLKCIcDOplRZqiZI0yaq0IZKxqwUDkCzwvQzIfLUbnJ8uTBRpFIqEZvknJO3DOKp1jhnfKXx2GHo9Ykouheg62SEUqgijJ4AfO83TfCnyl5eSL
#YPjUvLZKRnGcKO0p4vsM/BNJVIIgevMJEsNRnww2AzczvtSfZFFaxGRw8Oy3g3WRKTfQlHwOFiYCIREiyTZcBxR9VWpzaX/fWnAFgiBztVr13EC8qES0IVLE8QK9Qb/3fSXma38bEEqg8UzL98qic7D+ICIImy+CBmY3noyOg9Uw9W90uSWMBDPlCvqKetcoyIgpnHuDgtPUBWma6aOf5eO6Nn0USq+vHSiDf6Sqr3LDfqtr8QdjWmQCBeQv9NI3GdKtJEtem6ce3psIW0YAA6W6Y+g0/UZTwyn0xxTvCLz26l3l2FXkwdeX94NPnGYeCtY11MGShqog+t4ePufncXx9drbb
#ce75TTVz2YVv0FuaZIH6XraIq4rrd655B3WwMc3WycY45B6e4z1YH6N2XbRLKLioF4FbEoHm1Hgkas7azAUZFagfAlUFSypNBHltk2thYN1uhiE4x1+OSQ7ffvnVrydSbBn9jA5PMUjGsmslIVZMafgcnnsNSO+wnvdLlggSnFEu0KFpZ0N+a6iQPYq0e8OmYYet04casCwwV/wA1L1+aCzZiZFX1Ki4DwZDkadJhGuzx7KXnSHwGqd08z0EDDpSSm8ReJ1ktsxOLdnWCbCTRL6N+hxK62AqybGGSMI9F2QHXZxKKcDggz9IRlgSDd5Dhg11rjqhJnEDzHsE7QzzLfC5sXnl
#of6Vkdb9OqY7cI+w1XA4Y3ECE2WyySgjY8yJcQVWBIKjLer3VCDAUxXNBp/Wate2Rivi0A8CJxmHExWarHsUwZskK0hZuMrxsibetJCu7OlVh1pz7incSQzIZWTKhwMbZQe4IwkDmML9Cstp384ScA74Vva+3rCmvzpmCFDsiDG87/v+o+12VCRpLJfAJlk4q57eO+zqhk3ZPLL4ncLxY7LGsIxdcMLmjKqdSkLI38OfkMBsQwSsVQWHeocyyxnJyw0HZLkUro2qHc45kECUQgHG6OzdyYfr8cVicTJdXl+E0OByXVNNLGlAg8uNUkK12aDZu5XdDxGLNowncQdafSRYpPDB
#VctiqmB2Q9pJYvGWdiYzElEm92RoLAljMrYjAsdAf22m6p523XRVrWEtflObWOfGdtFcjOpiimKJIKx/DhnFgrK9X/XhFTwhcliueq7PD1Bji8+eIkfTsSUYycIfRpDShIofy7KQ9NiMdZ0dvpOAuhz9VhLqONJNRPZgrRL+e6YeA/sRWaqX+f+SIdfBf52dx489kaGSDFqXoqfvFK0qra5FnaguL7RuR9ZQNYfLuA2HEz6FdXPGLrewUIY5jkjfBvV6UGqS2HIfQAGMmu9CkKd1iIwjZmp0XRGW6tUx0ZsFVJtxnRM5zs6SO7V3GAB50fLa089TplqhNLklyNPT0NNw5i+P
#eYqz7rzAJaEuYnfQVvgfTre6wLTlO5MYgHVmMsM7ub/zYd1nEzdWBbRtdpjB4N5SwWElMJeKwHHC8dp37mzlqALMqhX+JIzLyQZ3z1eDl161yuhE7XN1LbXq5b9ElVB1Q4N02R+1Cyn1/Kbw0b55z63wlmXJmLRWZ4FjChh65prcI9ndcDw7n1/AdJ/CkK/2hK4x20HElVmLZridBPj1rneW0QZtmD8FNsL9U8AN/ZUXtk9zb+Va6SI7FrhXQIMKK+k/UEsDBBQAAAAIAAAAnF0o6qhBuwgAAF4gAAAkAAAAU2NyaXB0cy9GZWF0dXJlcy9GZWF0dXJlLUFjdGlvbnMucHMx
#7VnbbiM3En3XVxRkAS1h3cLmdXY3iNdjJ0bGHmPkiRHMGAO6m5J63CIVkm1ZyPjfU8VL39xuWXGyT6sHX7rJupxTVayiDuBqyWFeiMRkUmgwS2bglDNTKK6nX7UUkDABgq04ZAKO1ut8e+pXAxMpfBSpDA8OYS4VbKS6c3LY4AAUX2TaqC3Ms5wDvmb41wNP4QNfyXuOAjXkuILUCGmAP6xRs57CCUuWIAUHw+64BiFhzRSaYbjShyiWpRoyo1GFYWrBDcyVXMFIJypbmzeXtFZbCxVHZ9C1kVEFWiBAF0nSVLFRmeFWHMiNgLWSCzIClqiFq0PUUYicHrDKn2y1lgp9zMmU
#LaSS6zfolHv7M99aLBp4HZavCTS/BGXXIZzCUckGrNgWgVRy44DlD2y1RhA3Sy7wOQ+Oo7kWXI/gLfIpC5H+y65JWJ5zZYkgez3DjFyZsyxHmqeDwb8PBoCf6ezXi/eXs7OZ/Y8+79BcbeVIkW/744Ss7Y4TtL3h4+Dg+0Hp5I/cxF5QWHCBUjT8bq1w7MEP49KmyEVO/FFzNeM5TwxPKYyiJytO0gU/lSrh8yLPt7X3MyPX8XWGr82lkhQMvL79babZbc7jK5SOAae2s2TJ0yLn6RXTd/WVJ2K/hRfF6p1M7o7MDLkzxbpDac8SL+Q6QzA3eobBfSsfOkQ8u6AloLjVW234
#CjF6l4miT1TP0uOcMxVba8+5KOowI7Xl8yuOwcsMb9CETxJerUHpR3lOxOpdYrqXBrORYMVnaFeynBWLBdc2ap8i0bduMnjsyYwrykvtcpFVKWsTwFaiZnJkVMEMVR9KJsxJuaGq10yFI4xD9SQbfCLY6jf+hOUjE4ubEeXIZGDfZHMYj59LownEqDiRwrCMiqDd50XSx9YXGEb2RRTsZFgk11QvsFDPndTSx+nQbn7shefaVVQWdkdYMhQTmqhL2wW2iYLdGnz5yS5oQFDq+HQZDoTxOYY6Qy63k5vqdYDKizpLDzveZTxP4T8Q2Yp1xR9MIH9QuhH/JPF8Gn4PI4vylfeD
#bI2pilcKIHbyvNh4xp1LUQiGaDKdIn59yH0UyJPBCHF1V/sKBwwNzBLmyi8dB/btmifZPMPXBWXC1Fk9fXsyO/5wdnl19v6iKuWc3SMjsjAuBOngdWcBEr5EjEtNgXBlq6hThvY4FYegpduHJzIKwYgpVbgNqbNuIyHN5nOuuDD+pNJ0NNB5q4rWIfBMSfe8j1ggB5nqpCCquokokFCjtIuJLn4rPeSCo/tUZVyk+Ni6QBbaFLI8BuM0nZPWNsEVRnh85J9VCVoumx7j4Wwg5r/BP+uJWDflQsI9y7PUsbRBDGvsoGUWaJYP0VWsXwtFx/2xzPHNr5xKSyn0AN6hOcit4Sho
#VWhj09tgz0JhgNlOnYBwwYXCkyUTC16lyb3M0ptmTzV1UI/rkE9qIWCPa9tr+TLxBKUfLK6W60SuLdNn2MzF/ne1NC4TS7cauymSrielZAdpKVlkvxW8LW3igG8Q8gIqqD1u5YcDSZetnwt7yirt86qRMaFc0k+e45JuRZU9o/FT+75D+yDCRxE8ein2Xwz3x0l3cNTh97SMfZ41cqxCqLcuVY0UNsNliTrPEiW1nBugZqszqZtdmPe+q8hXdGOa0gYngPZHDS/OxL2843FrTb/51PJpKjxo+wJ8WwOuB9R0ILkuELtnxJBXLtJqWy+1lknG2pW4r+I6lbS5Em8rJ1rhegR6
#N5c5OS/neFhurDl4ziV3rI1mV8/6QjB9V+SddVgeWIFeIwLDy5O5CYSNphIErPfeOHQFJzLF76m8r6XBXxnL8TTQBddlklHv0U7dY9+LYAqPh9eIx9l8OKmn3wGcIj2kcAW326DQA3WIhiUME8tnpW0laNSjMZXleDgt8ZyDoXN2SCcOrsuU7cxKFSMv9JIZLI+CGoDPn31QUFJ8/jyO4B++rfK4+YLyjTKBJsf4/e1XzCJMxE9Yg/nDzZs3Jzphaz4efZlQVsZfJWqPvkUTFBVNvlTtJ0n1JEJ8ohT2sp5knOOEybeEEbbZHLVdo5e80jX6MkWjlxCvmMHpte3II3wrtYQY
#rFTZjOnXWCtWjVrel1uumdaAowvQ7AIY49pNL1WnEkoU1UQ7l/teOKSizhYiRrwwWDhvtQfPTE8vDH+3229uVhIaLZ5IDXvLwA09w6eWqJv+kuPT7m/E5bmZcb+68Jcg05K1A5oQMcFJP6p2st6cZvfivGsQDg42pQfHhr464bkdo0trab06xuZImF/Ohy8kvNet7in9NX41O166aqkGmeBuS2vwN+r1N9qTxXBLYKPb3hPYiP4lw+jBw+Ecqyaqgks8a3DFqpfu9o3DnwKo+9qiPJmeCwJvsLc3mGtPqbIqzhl1YY8viamySQpv4tKw2Jq1d1y9Cuhddzt/DdJ9QVkR8FxY
#7oQs2knGc6K7yd0R6h/8LExd/ToTgvvZrGzjGnU8QoqoZMKKi6IJfuu27OUTrt1o9+014Y787TANrUG2nWQvq+duYYrpn7OtX2hHkNpeQrshqxxDwjDnnu4eq+1BV9dWjtLVlNK6F4RYhz//m4lTuuy2ndms9pS6Igw+sgQqexou7KLYatU76AS0mi5RNhl2Yc07GOPvJluNe9f15T43G9as/zP/GuZrYkoGWmPJGbI3HtbRHu4TME8DJFwC8AecrWmCogo9L2wRshcDrwyh2g1487uSpyjWl/4ZJMLm3YjQvWqC8ySzX7HRjEj+VbcE9sIdUmbYLcMYGmv6f5reTurjJI2Z
#urqOpxmu7IbtXX3f1H1kr7Ks6vIKhiTMthrlr2ElU26p8LY1G3A7VG4yzbuPzO7vCzz8NnF6Zl1vQXPYrffb3dK97rRG4qTrbme3BHDvacB9WzLwY9hWf9ydUuPOGjLZERRvEWDjs0T5AEFbXhgT9quS3REBbIE4/8/jovdrpJeFReQNiPYMC6f6FVHhBfydQfEHUEsDBBQAAAAIAAAAnF2XolD1VxAAAGc7AAAqAAAAU2NyaXB0cy9GZWF0dXJlcy9HZXQtQ3VycmVudFR3ZWFrU3RhdGUucHMxvVv/b9u2Ev89fwWxGrCNWUK7DntAuzw037rmbWmyOF3xEBgPtEXHWmTR
#E6WkRl/+93d3JCVSphUn254xdLFE3h2Pd5/7QvrHF3sMPvH43x/PL8anY/qGnzO+UoyzuBA3bJ5mgt3xrBKsXK8EU2WR5jeslCwtFbsUNyk8Wf+GA35O84SJvFrGe5rwxcHlwdnJ1cklO1+JgpepzGseB2zFCyUSzUXa90xOfxezks1kXvI0R1acEfUr5L4qcGS5jvde/HNvXuUzmvOTKKOTLyuYJ5JNib4ST+DGl4Oa/fUFfhelKAZnPE94KYv1cFK/7vkCD/WC1H1azhZscK2VMGlGxbWIQ8MPP/3jz7JI+uwrK0RZFTm7PktnhVRyXsaf0/z1d/GGtJM3b2gSe2io/Poc
#Kr+2qYxJ5qeS0bNcOodpzov1U+noWS6dD+LLd0+lApsMm7UpE9D6x1NpnVVZmW6QSsScw4uGVi+vsswMeNh72Nv7cZvXXNIExcqFYAer1RcwudktvxEsB0NT7H4hlWB8qkQ+E2wpOAz9nCY3AtyIF4IlqeLTTCSbpm1GAc3TRBnzMtK9ayy63yx6XPKiRIcoUmSGM/ujwEBQTiLvVXyUwTjQlZg2k4ITYiPKRcbLuSyWl1VepkvRN06yq3YMX/B6XCPP2FxweCvwLS9ZeS/4LQANL0Er4KJaE4XgidpUzhUOHuPYc0PtvSb2kbS+VVtHGmBEoaLjVK0kKV8r4rez4OIjI3Y0
#rqZqrUqxjH5J8+qLO/i3tCgrnp3x2QJoWzXtop8roUqz/lzmgsk5qeomvRO5Z06KpfBfDurJwFoY0Gc8X7NKicLi7vHJ+Ojy9OLq9PxjTX9cSgT1kqjO00KVDhFDOgZUnvMUn/xRCXDXAVIXX/hyBUGAz8CUFOxInoqkpguQuJBVyUQm7ggKh4DdYBbAS8FKSm3x5Rsm7pCipiuKAgjDOpY8gbgiiiXAQwmeWJMFN2czXt0sSrYQ4B0As/B/1E/OMjEvMQDhSma4gGIE3pUCMt/LKkuI64wjUqclvBBN0CkXwLOochIOp6tZka5KVDZnU1DCTQGyJzQEdEIKQe/V+7JEmgJX
#ZRVWE07NWnO9NLMRWu/gi46VXhRyKrQMJI015r5iU5msYVNAlDn4wqKWYsQURlu2rFRZ04WtWzMlsnlkQqVI3pA2mMyzNZtWaVZGQGy2TDLw2BHLcQOYJDWCJb96dSymmYRlWQnUZtjWkNPYaBjZYCsyKW/RFH3/RJuOcMKFMd0DsoX3sjjIsk9gsMoNzmzn6Gzi7/Vk0nMkNEEaYN4JwSCT4BizexxHonrNHDdQ0xbO2QABxZGXRQgizEyNaqGjE9zkA71IdKw2LQdzenOeKeG9baKNDSv4r7bYhs7m/Ic9F8x6ZVGJTkgh0zN2nsl7jauRxlX0wxT2bnB8Oj4LADH6HxhT
#hLBCe15TtTA0RF0GfEZ1oRBYkGqYl/wWRBNgwIkiFwaU0TChzVSLCj43u0UP47B0HccZoAcmpo6yeBLrBVN2uhBLJngBjoDGr7+DgLAkmd+oFEDnnsAc80wgWNFWviVVoUI8GCKLtyLDZsgWJbIvEjhmRxLgaKZBFtQImYQihHTC4EwApLcBYYQrggxgxiFpI2lxFtlWe6hV7/mnq4tPV85uU0iKjQTkzx+4WpQY12J2DiFlJfIEtWN3Ch4UGpBH7FasAfWnayM1ebbvzGEg0/bas+rZd2Psu6+M/Gef9VuxWfXfsveWMLzWWQ5F19bIk5ySIuKIs2pgIF5fmRfs9x1kGDye
#HAzZg+OLjrQ2y/FQqyXy49gWkNakcBtyehleI5ZBtN6KVI0U9PMG1HQ4RVAzO+Ai0Qt2GHBPlkiKVWkOFgtRJZFlpGRVzDCZsKGAQg6aOWULTYiS9zmFqbiplCBjhjrNqAUXcySXS/QbA54kYlyrzr6mcq556iEqeHZeZmtM0SDBcqIsQHSEsjtMYcFULOJAi5BaaaTnlbwH7S9ElkHKfwRqK8Vg2OQDXqygaZTu7+P0+CBJxpQfDBx+sX50mMnZbXwldQExGA49Ks0GrawF1Ju0jhuriEFfJ1AwYxUpC6ASiCMtiZrI2NCOfxbgws53qnOGW4JOY1LXRiDcqIm20AvU1xj1
#pVm+ZR9gszJhBDgEAM5P8zt5C2rcCGT4aYcxsxexTrJd5T+EghrJtUOiDGkdhQg3q6QsTvuKQrDSgBbGrQUkgLilYBrJZt5DY7y0R3dAtJQddAP5T2sEmD8k06XYlvksLGZPeo0UBgga+6dXQ6dKxWTA6rKxvt/lFO3u3UBP0HahPDNraMLgWG92fKqsmInLhFKR8L49mox85tgvompl1z1CEClM2YiTTUDtyi8OjClQvo71RaoUhjzMF6CwUWydigwQmJzKVg1LSEOU3iwTHgCIM7fImWNejbkO5rrEwWQZTBeCELoLCLqQbuACibnJpP5S2woH/ovxERQGcnlOnTMI9a1Y
#C1Wc/suUMpIJHVRZbWtD1HWzVaHwxwZTKbPhSKc7GpSwtmJVzu9AtZRmeNa/JdV5Zsrf5Rc9m2oRhG2sf1+L+3bLwvbrHk/Le0hdrvsAzPrOQw62b9zxmiY0IgeCCxTKq4o4orM1WBuf5IlBVccNfQB/QRYKGSYU1yOK4OBzJbYZlHoDTjWrEz+2kBklelQJGq/FUhP+cCK39X69+ggSRCtfhJ5nvsTEkEXiD/bKvGiPv345CQYusytGL7jqeny8UrrRGx9yJbTldtZI+DGhxXkCCA6euaHmlnIfCT2kA4stG8YTpQp17dgfIuL28ftex9CjHTY/ywDdy6e9k7nalqePAhNL
#5JECkXpCsKeJVpHaHZxt3wcrL7S1tPzbwmioCvprw+dzAie594atoayYGQWMNTyhNs6NOd3dZj8N4lt7quj4Bu9HsLdiLgpqeett3iWk5gpTaDYv5FLv6KUtbBH+gf2aAEeXCprpW10P36dOsU+NBhsnN23FKcw8i9lYj65Mg6ZmBKvnW+esS3Faw5a4tC11Cxekf6pxNek5q226x9fS+O7GYhwD9l4aQHYfBRHM9Ytd5sSmO64g4g1cYT0PsNBDyNVN8NolMgkkkANSeGcPgEUODeZJ9SRPsYZk27nURq6KAsHVpHPUeOpyCi3Sx2r5C5SBhKDH+vjGPqrA8mlJ5sFBSUBX
#rTD/0h0t4FvTy8AgsQczldgAAi2kM7QdFducZVQ7+Bi4TeUXYvp5/IvuSFVOi9GsL1IrMUvn6UyzU9geA3xjqrqBYEJVvu7UYy/cHj757XKFE+JkihgyxYIXBkB+a/2+accpUVLfzajUaX+fk9LrtqJXrlB6QsTs+RyYG1vJFE8PQE2cggvK1fTjIDFfOwfT1CWDbDsTHHIjOjepT5JNC7N5orR8W7HnNPGQpwbQBCwDFInHD5KVoLu/BX5Y7bAEqZxgVxdMiHqyyY80osLibsBF39aRWDc9qR7WBla3WTfrlADY+aXPX4Nvp8kT0K1nFQ4Zjj6XebMBH6fJxD+Kb164yARh
#9j8sogDe91y1P2J931P7GHj9/NGDpA3/tYqq5W2nlfixTIz39lscXtQnv/Wh3oznmJpQTG4O5ngFKR0YLx7srKkpdw8VHLaxcFfTokXVni6b0y1u9lL30QdkFVjRo2dAKlCPBcbRWpSRGR8oEQJBp6kCPOQPJq0d5yOh6BGk0SoPtu9Y94FTZHqwgb5r10YSdo4FL2aLcQOgm/uKwFHDJmEmnRTgwxQrZlnc6hMBBikT+LfGZHBaRR179lGg18MExMqlvDNHjwh2oxYrNAbj+tyw8kB5JpfgvqkCB58KPP9JIB4kiM4unV6qDg207+u9Nr5Hnu5nAv3xWoHdrPrBRiUpP6wn
#o8TE2YiO5qTAevVZ9Jl+D/upjjmkO1Bb6o3eeHzBywVIg6KwCP+lpEIfGvACjAIMEpWuk54u2yOd1UoM9OQCRqUxyUR0E9DbtuTZdFcm6qVFj9xrYJHnyZ7bBc3fl9RefADN6asP7cr7XmVWrP3Hc2hf8scvWnRJ78txt1w9W44tdzh2Zm43zlWGhsxGqo5WhK5QbfvQyYxCnVjb/rp5D7aKNg3L/RckUBH9bV0ZiKAtK/0wQNpnrk1OD3ZID7cK4He6ek7CheeB6FOXmsx58yZyhfbY7DVqsQVxkCs5XsPLaVS93CppU+HLFZ3INPO9vt6KTs732RgCIklPmiJZoxVJLFfY
#DsQngVY6Td8qhN4zKUtMd/WZmeVwaZ5GC0gRdZ1DtOIP8D3AyFDpZnVLbChgdzUnzTBDEko4kYMDUgWoZdDfRobF0IfBOiEDxdTb3L4QaT/9Y4GHC0CtjSDuEp0U4za8xvaszSeGE/VvnsQrOJL0lJuz5ncDHIpHeESdjpTbB4GbbGhylJpLO4oMqZ6/yxrD68TPC6wg6yOPfdNso/rwBlOQfac4MpXaLhocmwXuoD7wvV236tmqbGDqMWV2eoUnB58h4tNt4X3miYLPBj7ZMAlh7h8bIt1XkqPaQ1DkXbTqkY+gKHRlJrN1R+y8AZrIJb9n7YX7ix7ZE7Puq7U6viq8xCw/
#ylJf1z3J79JC5kvIQPS1i85NADlqKGmW2OWQg91vVXeRwc/1YVpCAgXpOFS4MOlKfjrNy9ffDdovQEuH6xKM9DrF95NGkcMRhJ+tTMLbsPsqfn3+Kn74vnsVP3z/f1uFvgz+2DLeDRzz/C+DnPMEQnekDzjAwFHoCdT5D3+foM4d8adI+xyB6ovnnVxaoarhiPqwzZdGaw+mlvLOpHaXaxtcWqihIz2DElhYhYe/YObyP+bA7q37BKbQvb6cgVWLAjsV4o8KuxIxFdLU56OfiRRsAbOVPoPnDANcJiII7ct2Z6DhamlhhwOmzHjGC90UzJlYrso19Qt5fRlA4b2oYskzPLWY
#Skjy8Hqf7kQWBV8rPK66TYlAsoWnrrmF7sVB8aXvRU3Xzd+DIz3E2rG+sqxbOtevRt+NXk9IyOvX8PerCcoH6+DZMA7vBQVyW7q7MYG6X09wx8ewPeASnWmSluUUqjcd4YOmS+edBvg7/Li2uK3k7AAiWNtnF0kFsWhsTWTfk9cpJXzO+sVWmtisHfRSoPbybYuBLgBTFoGLb7KC0em33z4GMc4W09zrXjrxV18/JjW0V9iVCeBn+xuPVBgqtnVtahJmlz2lPgV1mqKHTP7p5UDXlYJtlMIXDMLFCaVPR5k5zA0X+Dtfl3J/LvMqwo4VHQuJL/aHIZ/SnwpZrcz5qPl1UXN9
#G2QjNTUrfeIJlxXgJa42l5bPvEJ1mOphRD9jslehag7UbQZcr/LbXN43x0ngHYXQfWcorr/5KNkRoPqN+GbzPIXWVk88aFZrQJNWqw/lNTizugbQgpoma306EPhxw58/sxlBcFK4M6AYiBKBY5TN3ysdaS3RcvC+6504pW193nmLPVMhck85a0GQetVqiUC9SD0RImavPLhdEbAqezy0b2y4dpSayjzVv7IAanGj/tCvLZxmU+vwKaonMqLX1bUMXj3yJd38CQZ+piDx7aMIoUG3JufCTuoMQ/wOOPpLcPL/AVBLAwQUAAAACAAAAJxdtbgOGNcFAAD8EwAAKAAAAFNjcmlw
#dHMvRmVhdHVyZXMvSW1wb3J0LVJlZ2lzdHJ5RmlsZS5wczHtWM1u20YQvuspFrQQSYBJJD26SVDHkWshTiSYMtwgCYI1NZTYUFx2d2nFCHztA/QR+ySdWf4uSclJzuVJpHbn55tvZmf2+dGA4eP579/NF/7MN2+zbSqkVownKwZfIcg04AuTsI6UlvcsjGLwBvnG+fVycb3M9/n3SsPWeyVEDDzx2FDLDNhuAwnTG7D3swhFpmkcwYoJyVIJdxHs8EVlQQBKhVkc3//KBG6Uu0gBG4Y8Vqj26OUgzJJARyIpDHWvCsHnJPebMSXlkm/Z2PymZ7hFmXwNx/WXlOuNeZvkrpBl
#36q/b2Skwb0QSld7B/XeTIGah2EcJXAR3QF7wYYqkFGqTxakWHlnItE8StQbuB87iAv6lzoT5qKrh1ZeK5DOpNaDkJFTCzQVdfwOtq/0+VzIc+A6k8Cq/1BU4V4lKQrZ2E2EZuMlKO0agU3pk0nDd6MapBTybe456nauE36L8GqB4UNeWME8ydWxsSXSsQQ2AHWmJPvE1uEwF32BtRRZsjoTMSJ1BStLhAT0MymYUP3zUHt5xJbIs4JLbCWQtuRzAsgrYuCGYiVC81tzuQbNMJLSQulQeG42XM9CpwNWYdh4ltyJL1DFYZ6C5ERUdS7F9iqHxoSpCqoFWJ9Lw8hw3DdGYRxs
#xYbm42HuS0PuMRuSr2Q8fNWTgbXpiN2UKdkAYaRyeCgvYwl8dc9iwVeIHMYDJC2PJPNnr4/NTg8NN7EfqZbwizfT95+v/emV//E1hDyLNSNyKLYTyUizLdfBxmPIdCNnIXYg/Q3EcU2pHVFFMkRdox3HLfm7TRRscPGWp4qVGv79+x+yjd1FnPlYVepEITg8m9robq32nMfxLQ++zJP4nvK4gRtzqQJ+uMV69qn53bvh6jTH6NJAZONrWLRXR5s7xqKwWOBT8QMC/QX7CTJ1eNDRZGzraOuziZ5mzlJmidIGFohtGoNu1WsD//6Iek5Hy0PnSyPJbSMH9j47pKjpChQxoQLu
#nUhexSL4EiVr5ub5Y957fN2XRpNupGSp5bd+yOaZTjPz/7i7m57p10ifiRXV1Kf9C6goEhMThLQHsM4n++CyrF3H4pbHJ5en/nL6x2x5Nn893at3aOqmyNSUp6Te2HFqDtqFhBAkJAH07+xdijJGlDBRksGod99+w41UUUJJpSYvgz0UZ7+8fPKsV0iXW/Tg6cWJqgcU73OnidAPaCxKeCPww2ZAugGlxyRqjsC+7DSycz56DdqVu37EwkJK00Tb6ANGtrxzE2BPD5msN1LsmFPWtTKyIceArtguwpACCsMSg9La0kNMjVGXBKNuZen3tvsloPNoX/6UuJQp+RkhCiAlZnhF
#3/K9gBqsrEQskbLpwB4YYHuDn5/12r+3YOYq7SrJ3FO5zraQ6MtI9WVPt4w2mVRV1YJfNqeGG678vPrj8ubqmgzwF7lozlHTfjYXEag9J2dlQx+JMP7AA+o0qffGFoEdXm/spKVLOs+LKJitLjY6H4qJ5S1PMJIEk3eaabE1Z1xu4BUEQq4+mTDRvi4B6oDlC5bC1xIPnfFkT7ZVNiyrHqN69S4hWWMGuGt9OIuMkDoAh5bS0xxnSl17N/SbTU/u6A9rery1f1z9Y7n80KVSzrjDIA1XgP19rEputPhp4t76VgfcmZaFCoeZvgSYOD125wjdcJlQa+I0TreiBuZFjprmkceo
#d6R11AvR9HWgvcJu2PhyUnnVLYv/t5r181OtZrmJ7jb6Bray+2/eD7SdPmLFlUAxgNVzDE1ixzQcyeovmpJUCkEU0l0JLfDYpVivYeVi+aP3emLb8DsoJjUzzG0x43Q1wl28uf74HKekl615KNdESt/xbXVWfc+FBqWHU9juNAqhvXeGNba822iFYai6NLzBFmBZmWTuV9ylbWLbZKu/t0fm6gSc3/4JgbbvVNwFV+qinuwaAS1/9ZQ8y+gnLX2WfLuHr4UWJCpGS2XxLl/VbkuaZbWnCzlcYbsXJw+Dh8F/UEsDBBQAAAAIAAAAnF0pbAUXVhAAALY/AAAjAAAAU2NyaXB0
#cy9GZWF0dXJlcy9JbnZva2UtQ2hhbmdlcy5wczHtW21v20YS/u5fsVCESkJMtm57wEGtizp2nKptEsOyGxSG4VtRK5s1zWW5pB1d4v9+M7MvXFKkLDfOFTicviQmd2fnbZ952eX3z7YY/MLp72/eHk0nU/oLf3tZlsRCMc5UnF4mgi0EL8pcMK7YXEQJz8WcxSk71I9V+IeSabilqR28nO4fT45OJm/fOILHZapYcSWq2aoQmUIaMp+LnPEUH0l4xAsauIhzVTCZCvgLHi14nKixo7cTsmNxGasiX/4ilmMW32QyL/QSYS4uYXoiQjf865BEWh6WaVTEMh2zHBnibGEesEUu
#b6w4wR49U2GmdgYwKknkXQJrVfS+weVv5K0AqgqI0f+JXvweZMPBTC4YzzKW8eiaXwq1zRYyR1qsVCJX7O5KpI4easjRO5T5XpKc0qhYMSUK0o4E2fK7WAkihIIC+YCW5gkreH4pPA6PBUgCIvaLvBS0GBO3Il+S3pkqo0iIufrOo9pf8ESBzp79sOW0Mklv5bUIjF5IhewDrZHxnN8M3XJnR/i3KEQ+fA3M8kLmy9F59RoMBY503jeUJnN6NdIe07fetcv6KsrjrBhbxzqrZmhq8YINg1QWblLo+QELUFH11zW7tw2oFD8ysuHvXR4XInjH8xT4Zr3T9DqVd6nbB4OKrwGL
#ZJnMGRKdkVFg68zDniOVkymMfunpvZEbxy5PxPsCJH8liuAk56lKuOYU5alWYcFhLGCVwZ6dM2DBVGipBlZdA00YtOGJ8oztX4noWu8q5++4vbaZknp7cTbjc+B0IXKRRoJFPEV5EsFvhZ5oBL/iycLJ6JZAq7RrHHTK9hT4cmG9yNmiw0RGOStkPTv7hqo5xXBCOBDYsYeAAqz3g6fpMAx7rb4zQk5rpgJO7ALV/wS8WPXBpsg17p45qHIwhV5ILDmDACCgx6Gu45yhq10JDsAY1khprzSK/IkGsKDykcb28lztQSM1OD4Bk4M/lUmBEIQOkHDANECaUpDXgDh8yWRZZGVh
#vYV0xwmq0VXitJAYQRBrlKoL0jcIBGC5y77ocoWPbCoS8PHg7ewP+IcFvyITO+22r0iut2SXd7WhALGqoRXxGHjtmORhNq4+sH8M2D25DDyjDe5I4YQsOzbofV9b0fA+1OQDrQMxx3XYj+0sBx6THsOjFg+2msHAsFW9ingRXXUD4CEYFYyFFiW/HVRbajBm/WH/Inz5PhIZ2i18DfaGmDdaj4Fgiq3vuzKQ03QunzIBmZidZ7ci0oddv42+nepsAB9Z16N8QZnADmJf5bK8vPKCNAMOEPI9CeNUFRDfARfbom9BO+rPUkAAnrMS1mqNwoQCKPed1ryjj5CRW7IPhmqU5fNG
#atoIjWgd7su04KAH0OywokDQui6yV5ukn5aJ3Q4rMPsk8Rk1n4pNwnN3qmGcpy2b8J1oDb+HbXySxyM1VWborcTrRokEDvwrecSpmfc35hLGHu2o3NDmg5mEP/7BRMJYcQXvkSNKHHZhHyuZAATjUJiGT494cdXpEY/MSqzZetWiD6Qhm6nJBpAvOjTTEVdHTxglCOAGTsLPEiOMdXR+kqFdsOZK9dquCgS6uBXQ96RDITAFvlNozXVhg7xdL4Aa/BK25mwhE8y7jNdT/ACWEwVujztDaqiXYHi7ypeOnp4bQn4Vm8JSaXZpHE4GiJL5JU/jf2ORLBC9C4GJIhaoJmfEsXX0
#73JUPwRU0A5v30AMGHnoMS1nNGGX/SzjNKD/D5DagLnxDhVPIIjpIcNqdJtqa7RH/k6zxvbee25m37qVjR/UfaDqUtiC23g7FNu5wC2HTpnl8hIeKSqbBY/Q3iu2nkA85AW5ko705FK5vI0xRbWANTnQqXtE5m4pjre0jc067CcYjGZ1LOBE9BLFhq9OJ+xGziGoaYqAlImB7IicTkMiOUqsZwIns6VdFjLM/SueXgL5eYl2tS0BcJDsinekBzq/Nlr6lATh7NxLEdT2xrOhKDjvTyFDLaaFyB4570RCgoXzlJ+UEBRWvEASUqaAaeJP9pUHhjZUUv9jl1U8WJuhySpMnVB6
#6ZH1ndfPffbJcsc2s1tdEX/P7AZl81hlCVROKQjrGjnOP+J0Hkcou5vZNxNwF3RG90V7dH8gsjcloTlHhpV946nN6PgFWzvc6NezVE2CtkgGKYW8yTCd9vtZtoiM0JgKcwvutiFlGTJFJMSuIPg/YrtHEPtullCs0gHkJAlQmMtylohAQwNsJq48ombBKhHBAsfUZ4f6nXoh0E+8NtXeypDadGySwOi2LppftTvz1c1iCPjJM2oqgU0yr7JoN/kcVhr8ymciGXhxfFNX9cfrjNbyT0lut8C00Tp1tZJc1asAO/j585ZCVecWP0mA9l6VJZCDmfGb1pCPDQ9E7tNCxBwSrEsa
#Trhi3HO1SNuG6jCGAVcmVOQmRwxwN6GPYnAoVQHBn/KERF7GUeWkjwwPRKI7OlCS+P/g8F8ODg9Xbx34vkH11mToc2G8FaGrVGnpTrQiYBdePAh8SFKD34NN207b/H1I9ZrTQRgkfthXBfcemx67BpPSAFmSQEWgm4EOy9ZVL1MUDqQkd13IMtd7v/0cjcqXMmNDdR1nGcyhttUU/rAjXugBMSa0Qom0qNqLX4dsugR5b7BrXGCQzKAwKBrE9mEfFeJYjziiAVgGzeq0vjGHdZpZFlSqaJOf3ca8Nbt19L4NKRI4ckabayn5SFh58pHL0xRzWYQNB+v3DMmvRLVBhqXSgI24
#bIoBnoxCtu+XAgjtWA3gUFHcCTzGQyhC12pP8Cvc1/78jP0iYLe6Fr5pxy/KhHE9M8Ni1mZBJiPNxQwLWNgvcWRyos6tCNvvjA5xxfz8xw/3tcHvIBqI4gB7QfDapAg4ww58FFo+Y69Kns/H6H+34DPYt6XGA2Ry09+nJy9fg0yUMbK7uLiSZcHEe/CdKC7MASkdvmoOY2U8dpdRPXusae2ZxxV3bqDX7jMcU1yqtz172HfvjTYcDJRBlqxXq43Ro+5YD3S3s3MgZonktE88YdFEdYHBx5Xurg0C5GAAcAL/NfQHOo5jBKUGhdYFZyoTUbyII1KL6TQ6XU8LmYHXUcrL0yU4
#IvpV1c22qvaOo13WDfWsbbgmUqL7lllIp0p3UOOAdJS+w36AvQSMLIgxeKtLX7wDoDAEwyRtLGoL7647Q9mq+V1LnrrLvuoYMlGqFL5TdmD/GhK/iRz1SJv2NOW3MIPPqIVo2llGpwH82CuO7X52J/NrkF7cKHqsKVMBDxkFcjMcNdKPa0gGMPGoOxQ4UncCAs6Wy0SPZEFkfI8hKdxf+CBOS9GsGHAlTJIw0VCDjUaugnvXvErI57vEidf5oUzCym+lQDT2hbXadAiUcaV0Qadg42MYtecz2CwrEJp8qDUOC6wt4ktzKKtPNSFa0SuZUqIPu+4d+atiszKGxKvZotc8RyWg
#W1q8oCHaS/f1IzOb3lj5zFQxd2I6fXxk78AzhO3LftAAovttRtipnf021evZFy0nLBfnLNCDaiyO2H3Ts2Kd0daZ851q7R2NeF4l4/2cUKJyX+cpthX9Ok5huyjTqzbjwRN6WsX99pFgs1TcAbQ2HdAN5u83JeuNBLLUku2tpHOuqY0pUIb/63+I5/djBCzwCw1gVlvwp/MUWEkvHvwBu4ANKIUbjLa1PymTJuGJ42zVNgDCXiNjj9oWOeAwLEodYN3qNliuqkMXyBcAUvSlKsh16DgeNyTBa5XsVDXTrQSrNZBEH2+iN4z8LVnDpDXO2vRtdN4KcS7Q63wYPEARbuJUoB3z
#RhYKmkr1/YAKG/GBMknorn9OsOLHlse6Bz/ou6637We8LtHxdtpipVpo8OaOTexvBhxeN0qH5jGnR8On37JLCSJXeFhsdCwbd53Hxl0HsfXtZhpCi5ZztFY1fKdlX7lNc19zBkiUoxKdGPITKCurtox26coJiqrq3K0Mber65045+kGVxPmMbZSaDVYrn4FWXMXB8+dsNYttS/NWY2Ovk5ZtQnxl9bP7iT9D5ojKn51xs+B7ylWeVtV/uYnpV97N+U/ZAfF8cdjaudF9GrI+BJCmiF3NknWe9A7AfrKo1wv481sQZ3rQuam3m9jaAyADN7yEsjWd78sEQuD+kqeN7Yk/jQWd
#6/zArGTNJfCWXW1a/RaBsxOd/i1TCGpQZ3r1JIQZmwd+ZMDsS8A/F2dWyBCpzcDvogP7Lh6Avpp51kFg6yz8nR1N96mPq8WASplVDTBAsovv/BvN8GTYfflgdd12blef3rdE7QubDvq/N+LORcGpKNDIbk/r69FY32A27uUHwcv3Rc6dHTvM+5G9LYvgDSi5tmqd2eZFA/sztXGzabXQFw9stYoMoVvqklWFD18+qHPQiFBPisBfj1tbZU8Ow48PR/97eOvXoi349jnAVrXY9iHEbdLsfRIW81YeViC5n3vqmXrXcU0nUTupr8OVZFAH9lY6bVD4WLeq3OuhVnxdVQ+p8/Ps
#62/Gpm1t+8lPvqMbyW5wWdAhlpOu9Y5HdcxSQ2p3woUmwX+e4/2vwD/TKeoHatoSNHQl8f6Mav12rLv3n0ur686ETJyvlRSdaq8dnta0blOZT1b6am3z1Do/jFOeYIlA90/xvnKMvTN9HKAPoxb+TYcnWrgqcc1lETrKw2IXYf6YVjcapTctn+rorW6aNmM2qFEaWFHwNoA526A++DVeY4VsTywWkA214PTvAi/p1XV9oA/U9V0r3UgEe2AHO6e7XSYZ4QXgZ1ao0KqTRMQuOfWOJLjatqF4LUSmodt9PIE3GelauP2CjE0OXKtd4W0gpHTH8f7gLXWf7Qc5/bjZz17pIHS0
#wFdayf0sj294vpzYtuaR/hsm4rFt3Lixohc+q2adQ+0n2EBfC6V2cNuYtvs0EzOMmhJet6RLlPaDphWB9JctpuFGpx7UaQJ3iOStbRPTFVJzm19311y/L7oS8xKNi5bQ5qHP+Rr3l9cypYWinvlbpKA/FOnqlX+6BXChU+cjvhVcw88NH9VD5NrjlB/tcuFv+FmQvgnkbO2B1KOOSxokXf/QF6HhCWCooqRvSe3q202Ja2cPrpUZV17fUhdZXV5oHdplsISa4nVuPbLe5HZXpxxMN+xaMYLfd+Get2Wrpl7TYSOH6vWHDdLekdsQ/FwDz3jD9LF3SjUcAiGpaulO7+RC39OX
#iH0G6lQr2X4Sp+QMlTWIQ9uFbWlT9hgLoB5rv+miJ9tbLod5LNJ5QlcH/Usu+lCqjZ/2tK/e0B+C5Y3yR9gx1CLoZn3vX2lv5O+AlpZCdfOtmQlssjoasZ3eyJ3C67K1smjIpkLYj+34DLYs4c9cFHj/0Z3b3q+5YYJtbfromDCr62gZwp45iG2cLq+7Iq9vb+pDaYus9iwknsNfcbEc4BEEvIT/mmewM3M2nE4ORnRW78ghlTsIuoH+oOdXGYFDmoIZRsOUYCf4R7Dzz5Fl6u3pydHpSSWqHhy+kDIRXpHV8U2W5TjLJd6LMB+G2/sE3qdZ262fXbVdHTAeYb/COJsayUPA
#7jSKM56ERj8To57z8Rj2gzkzHI5CDAkaAjUgWJmhir3f+g9QSwMEFAAAAAgAAACcXfrFqD8HAgAA1AQAACsAAABTY3JpcHRzL0ZlYXR1cmVzL0ludm9rZS1SZXN0YXJ0RXhwbG9yZXIucHMxtZNBa9tAEIXv+hWDXIgNsQ5tyMGUQOq6VBQsESWYEHIYr0fWYmlX3V3FFcX/PbuSLLvEDrlUB9vLjr55897468AD+wTJ4zyKkzBpTnekDSqjYcHFSm41zP6UuVSkwEjAssxr0LU2VADLUKxJB15L+T5LpndhfB9G839BJqMDpFSSkdYORkJXigDzHB5CKOSKp5yh4VLYa9wQ
#UJoSM4E3uPHSSjB3A6F4kRsad/Ae+7dpyVMYftJM8dJMYlRY6GAqhUEu9C+qh/4iQxOm/mjU1btnobih8U+pDfhPbcHzXnsj/Y0P3Qg+jH/Y81rJSqym0t7BtEbRgxWZSrXHXWvRcasbuDXWxNJwsXZmqA90PCTgPNvbHwS+95HpL5INL/fIbsCLs1a86b0XuEUN2pJKWl1CmRNqggJFZSXVtmgppYFaVgri6Um9J2x7pDyX23eMG0AkGnorwQ7qbIrlllSS2Zd7kQUallG7clECqFhmR2KWR0FH6iZ3ttN+xlTJAhC+fF5yc4zdNkHYL/s7RZ6DXUCE6ytXFiW96U8z8cKV
#FAUJ8zyZhPr66hs3cadpTL/hdEVUkkKnJGn+UOeiOFL83nbYRYDhfcadCzUwrGwwTRB2JYiECyPNOduQGvl9n8TIctwr7UhzLGhy4Lu8GHV5uE/KLfq01geBy5yOF/qc3P+wPDtv570CUEsDBBQAAAAIAAAAnF0bFB/newUAAFoTAAAuAAAAU2NyaXB0cy9GZWF0dXJlcy9JbnZva2UtU3lzdGVtUmVzdG9yZVBvaW50LnBzMcVYbW/bNhD+nl9xUAzEBiKvHfpl7rotdV5qdHEMy1kQNEXASEzMRiZdkopjdPnvO5KSrVfHSzdUHxKL5t09937nX3d3AJ9ucDk8GwWDwL71
#JSWaKiCglkrTGUiqtJAU5oJx3d1xJGfnk9H5xFEE9l73vRAxJbwLLS0TCosp5cikQA1MQWj5R29B6CmVC6YotG5JrGh3Z/e3nduEh5oJDgP+IO6p73iPHZOR5fHNCkUaFtMI3qXU7pCpAE/x0jtot1Qo2Vz3RkSSmQKf8AiKZ92+4Jowrj7SZXvPUe51OuALubrpTp3WWi5T6VYYYkuBobgTqv0BQh1JMadSL8EfET0F78PHP097V8HZ8eTiYHx0dcpCKZS41VcXjEdioWA4ueonUqKQv6hUqPpVQWcP/CGZUfDGo4Aq8/2AayofSIzfHEkp5IEzWKDF3GJ7sn9DosNpDu2F
#ZJr6H4TS4FmyHpxzchNT0AIiiixnjFuvGbekPoVMP/QbtbejHrTarevu0WNI50Zu9xRRkTvaQTjHePVOioRHfRGjDcc0Wltr7S8THilS+4/dQtvnQq/uOFetzdut6A4+/QqvOjn9djFi4OR8ADMR0X1Q92wOqAnMpZjNNRiOXxJU3vgQNXbaANMrBgZF5vSThDn3uFBYRZV9a6NeJHKm9EeOvRcUcwXtFTFlDbYPC5HEESxFAjG7pwXpFpfLiHKu/A7t5U+843WsrnvLvby21Whc2dnxRsslsUmDNI+Ggr+PRXjP+B34EzajItEBDQWPFPzyCvzAKm6v1DBtFrc2/5GV6/fR
#Hgk6KYscSedCagXGtYk0dUUBF9x3AUe0AURNPKr9ajyjoZQlQk8ukRXBkDZOdcF9Y9A2ImrA4x9K9oDphHZ66Dmv2ZOmbKp7JNWJ5NDiSRzXXnqqPS2nZAPbLD2PXTKsw6WYk5iI196W0osnxbcmVOVAejGsNMuzx+ZZnnc5rs2Tq1ZFHBtrzAp6Ta2pKr/+RLF/lEA0sXjaVLjymlTTpSX/05xszsdd24xKge965w/JRlQ8xOqZB6LSjlkLsir4b7jApkT9s5svNMQJANqG+BCrJlZH+JQOIKeEYyOaoajcR3PJ2BZb/QP2ZSo/93oTkZ2aVmYHHhRl3pEdRnR7SBfWIcGc
#cMAwTKSCn990ns0s82zK8jTDP42CPvYiMXP6fP7jGwRJGGKLW40zbyHtq7nMW/dr5CMZxTJGH5myTiu0DmWTsBZt5cimY42DcDZKjC/KfXa7EDTPLvSnNLy3iFaO/nH9oA6Mf0hdxzcCvHFhVE3nVLhZAs4Cr18fUuRPNPaJvJ0myzk2k9Ozw8Hx5XVwNJkMhifBC3rJ5pAwJagQEUHNaL5CrBzhLXanZV0UuEioO92yQ313/KYTTwF+U8zWo62e1BTx77PxAbi0KFmZxAg+WrrUwyDlAjhdlC4tyGrRqc/D+rf1pzpPrBvICx2wbt2pA+o2vLIfcjUjrRWuEdsZ3b10U+Hl
#OpHv4unNFFRDE84J2J7X8zPB5maeCW8W+K/s98we9Dye1OBmojbFDgsc0bbKJQpLFm4WZEHMinHrUJiCWV6zHf99u13cmXEXyWeWh3C1zqiAuy/jZlFneoqTR4UJAg8JD2lsCV2dXI09NRNP7QJVduM6hoOpWPipC9+LR9fSJ5JwFdt2DD5u5bCXL7bO/ikN7kNbk0yYjg2Bd0nVUHjgXRDJ0XBezWiaxTcuw+a6V9f8MjX71j5j+jVBkQ0Dp3myhWH9S0U1BKuZ4EbLbPnckBBeJTAbfryBQ2H30AVB/24RA9kOWg3pSxrHYlG1Xn457lgj1myu/58Ja3/uSJ3dg75T12RM
#pvBzqVvSs4oilZl9YbE/7fwDUEsDBBQAAAAIAAAAnF1MdZNq3wUAACcSAAAcAAAAU2NyaXB0cy9GZWF0dXJlcy9OdW1Mb2NrLnBzMcVXW2/bNhR+968gGmO2gEgY0regHpq57mY0FyPOmg2GH2iJsrnIpEpSybIi/33nkNTd8VYM2IwgNkXyO/fvHL07GRD4RMvfrm8Wy/nSrvBzy2iiidkx8sCeN5KqhHCR8JgaqUia0a0mKfxiNN4RxbZcG/VMHmlWMJKwOKOKJWTzbAFSRk2hWDRwoj7MltPb+eJufnPdkAYnhJPnwKlIatxMglwuRS2SCXzOBdx0Zz6jaB1ViBdkz7Xm
#YuuV2lFN/mRKNuBnf8BNTTQzxEgyTGmmWUTmAi7wxJ2r4EAuFYTtcwPawDUiU2Ko2jIAiGmhmd1WSqrSzMXF7cXV7G52Sz46+yusOzByJugmY9fF/lLGD4j+gevmE+8zkiq5t14BB9BMbvvov2gGf+pn/sga7tQye2SgWqEUuCoEBRXJqdmB5VvKBRiAoHtZCAOBcpaQXMmUZ1WgZr9eXC0uZxXqT8yEn3wyzMtc0CT09pGhjhXPzblf69WoZeVoPTj5YZAWIrahfAXtqxWXU0X340ryaoFrZpgaX0Hk8ORzsB56Qaf1Of3ETbxbD7tOCZxJwzJkE/J+jAp4hHYSNSwqf4QN
#wPMmemBxeUrGoZCmEhBN0bMB+QpuVvKJvLmWnSrRdZlgUo+G41JY5L/nSTCK3pAXpzocsok/9iIw90tpgfeaNRFcZw1c5hk3YWnZAmJPQvvf34pwUV9TEtSf2KiUd27hEUSIhGjoNfjfg0etXBsCP8BFCxDd5Ewsiw3cGvuzbnXqyyuorqEjaq0tkCvUifUmoqL78DsCpWxkStsjVAYgRZFlATioheLqe0JWBRfm7dn6+9a2xcZ7JBSsFBkiG9j4lZfOz+/QZ0qDTHvmlKwUS9cOPQg6qluDXKBL+hi2lA08C1FjI92IAMa4hdU2Z7VYTgtt5P5m8zuLzfp9X/Cti5wNQG/T
#uR+3m+HoHbPRnZCmyr0zH71jh21mLD+eTSek697eyXvFDfNa4dlXzK9/pVzQLOvmSy9NppmEeAU9iJcB1NC71xrddMfiB02edgwYUREgK2IZeE+BSZhrSYp9gYpFptTgIVPk+G3+UUcbGgVxlwLUBxHQIx4ZZH5V+y4tmPMdpiGH70qHDa8j2tSn7KjkyvW4U1IIoIcE2RabSSxFmnHg2bL9aTAB9Sm73H/So7r94w5cGPrLF2bpPXmkfbTldfrHYbRm+zjeNXxLaPPQkFmbE0zNHh2TkH0hnZ5W52jFzzBPWMfzV3tcr790+aTuJx4s8tUVQhRWGymzdSUncnUZbjB7zgJX
#eN4MLI1W4A+WV3kCM3VQb8WYcAcAjhXTEpsrpkJZJ1Uq24KxrQ632wOHTXzNtyIEn0EWMCaOldZnJFhAc5J8fiOEhO6jyUZCkwM+cAPqE5ANRmPDMEIk3lGxxTVcrQCb9RaRBeQeUzg9AekQaVnBUl6Es5aykpbPOlcshwEqgXM4/jXxOtbtoF1G5H5HzTwl+oHnTnHUDCfW/6MUIU7fVInHBrmDWN9ch5bNvVx7HmcoYXBWxWli5Nw3CpopbanVz0fDoh7KsHqPQPngjQJbTsdOIuDIzSxDmucZtqy6Up11vme2rcHPSZWoLiUbiUrjLwVX/jnmgSVuSM0kgxPdVGXc5qC9
#X7/glPWv/dR2lGdaOnam2eLAC0R/OjvIb5UOhwaiiqCa/b58hkNLNAVIw8p5sdxy66CH1yfFErgxZ0+pwCPIBHbS6oCOmpxgh+umhJfBvzW5HD5tNrecfryN2BmmS+ig6dkleSEMeffAPmbSONygvWeX3Tn4YASiZTVJl1tulF7BvA8rP9/C+orHSmqZmuiei7dnUesN6RMXCYzIS3sn6Liw/+vw+Pbt3nUUcSD2fTv7o+Bryh1ofjUfNUqj9Y5lX6cnf8tZFdGgkqMPLKVFZkbNiDbvrhzdrPvKwTuFfGDhPfDAnc2piujCeu1e0Kxm4dLi/phha/DEFV6obbFnwrgXiWr0
#aDR8L+278kp15GXwF1BLAwQUAAAACAAAAJxdQhmchnodAABAhQAALgAAAFNjcmlwdHMvRmVhdHVyZXMvUmVnaXN0cnktQmFja3VwVmFsaWRhdGlvbi5wczHlPWtz20aS3/0rpixVkbyQvKxzu1Unr28tS3Kisi0pohzXlaVcQeRQxBoEGACUzLP936+75/0ACUp2krtjVSKLGMz0dPf0u0d/33nE4DMc/efJ6dnoeES/4efoY10m47piST5hEz5ZLrJ0nNS8YvWMsxHP+Ljmk5c8qZclfJmlVc2mZTFnCbtOxh+Wiz67TbJ0ktRpfsN4Mp4xntflavhILHh4NDo4Pz67OD49
#0Wuec5gsxyUZny/qVbhMUpbJit2l9YwGlWVRsrsZzwmoRVkseAmvpRWbp1UFC+upYe205NmqT/uZZslNxbo4T7GsWVUXiwWM7sHDlQATJkxqmCjv1LCjvMgHAqKqLmHg8NHOfzyaLvNxnRY5+5HXg5OinMN2/5tPPJiPJ9VLQMsLwgn7RAAtkjKZdzVs78/wd17zsvsGoEvqolz1rvTjXfEu/d4T2NutfMQ8Yyf8bnB6/U/4mo1WVc3nw4Miw1EAYjX8kee8TMfD10Cn92ITV9GpAF53ss6a2X5KqtmI6wk7rPtejh7RNwfFHPbKy6u9vdNykuZJdnyTFyU/SCreE8sTDR8C
#/yypjnNitQDzMOvuNMkqLrCWTll3kBe1wujwbCQWHJ4Jzkl59b7j81znqifJZsE73J9Mul0k/EWZ5FWWECMMXvEV64jJ3wgGlDOvOmzwElmk3i+B8553w2V6vZ5epaSDAIwxOlgCc84FmFfPDRz4CU7Hs5AxhhfFPp6Zbs959UhhXe0nHPblkfg//ZgC0fAId3enGrlpDvtQqPRh6dlIQ8RbLw7gWAEVFBnZAA6x+mVv77g6WWbZaflultZ8tEjGvKsemjmc6duwQV0uufPCuACJkFtfyp3SZLk+zfYkIRjuDsOTRGwSmy2EPyBc46txChEEa5BwLyb2qfoGuPEFF2cbOdYG
#YDPP3pNfN/Dql0cAwN8fpsbe5pPi66qyt3mWfgj1ZB+WBe1ka6pigWhPsj1YTmot87zUGtFoMtJDliLMC6EI+wzeHXOGZ4vfctBhAnoGXMGWsMOcs6naZF3A3ECmkrfRZRZ+vq0+cwjxcJ3mwv2/Rq/RDDtx7rQ4hg1YkWcr5JYxryoUAQsYArx5D3VnL+KqvO2UkUfBKGW/klKKiDuH4Eb94+jWKsyG9E+gxoIt/Z6qzD1A91BnDtm/jkpzYHqQWrOB+zqq7Z7c/yAVp8U1qAlWJncA7g1IE5D/H2DLVZ4sqhnwaZqDzE+QWSp4CkKCVbNkwfswfLwsSe3QkGp5PYAXq3Xa
#7WWaZRWengmfJssM1CucLiOXFlq+sO4vSbZEvTdaXgMFqh6rCjYp7nIAkCdzPaNSsECpMXh28GwCwII4m6TjOrnOuIAW95aUkwzFXTEF1w+cNFTkUtNNUxhYzNMaUD603MrflikS5CwhvxFnflEUGYeFjj4CMkgdJrdFihIB1BYsS6peqWMALGGgRCdATQTRnpp0qLAmhE4GTMyF98iTMkt5yUAXVyjsWVaAZUHuapXc4sRAmLImg6Ny1bCm6eBcEhOQN1KkvJfWVW/beteoCPU0riQQcZ1tJJyZDt50pEM9K4s7tv54ypeVC4WL93zB0AZsQVwJuBkraa7k9zWwwtU9QZSi
#SS7k+Xg+FhzddUvnAo78c3nISdqt3484S652NmqNZhyZ4+5AIF4N5TS9JBES0y0ElTPzelT7C0QWEQj3JhVPnVctLUazfEjzyQlwOEzRFqpX8ArBZBSe+xYOYF8YByMBBu3mwNBSB6nPDtsHLrwBUQciZFxjBOmaj5MlvIBnvljWi2WNsgiECYBV1eBczFG6LvOyQCkp7XVYB5k54wM4LXMhK6qhu0OSM8+YB+MhfPvIg+nIFy0gUPjEBM7IhwGJ9emLlHdibXa9qjl+D6I1S4BF8uX8mpfDkOQa2QNipM4LMHLLVafPOm9A3qdCT3Z6bADThwSnjcD5YspsBomU3BBehvtL
#0KB0ooaePqXJkGvx9RhBe2A6LwG1A/4b+z7KaRKDzz3L0iUpUtvbJEyotiigsLYAKiHO1nox+pe/YuScVey7Z5vsaPxILm/gWXwavGKOsHXYglHE7s/MUQoGHEoOxA01YNA1wSuh1reTY9IWaBJkYs4mSaYMidDklKB8h7CsV6AD/S9vsQZLdLMBSKaFRTJH9FvRCEWlJsF3WqY36E9mq/1r9ORgrLX34CkxKMlTybaNQ83OfjGaR7KleTayyKkQ2sYG/UWYbzCtNj6V4QnC5gZEDcqjnCUZWnYrsKTKFAUW6BuQDyCgsqy4G6DUWmd2HqNxhgbmjGfATAyE8AREGgliGc1g
#6XyBNtVdUX6YwpxGtF1ghiADGObJgs1hWTCF4ZhRoAdVveIToeB/0fboGbzzJln0WY5BFWVpkojSc79Dm+7oIxjSZKsSht8lZY6+BHrs1XKxAHk96TOuB5HbhjQEKxPk4XhG6Q38OhM+g30ycPA0LYXcZIhNNJBB61xnxfgD2e607yHbBw1WAEJK26SWwYiSz1Hoq3dck/MCEOghYV8Qbh+JgwGKexme7+n1I1RLJvDRtQcUdJreX13tWme16rdeAFzEGaH0alcRa4vVNwVlBHQAXAN9nTjWg6M+JD3lLmxtp3WjjSKtD29qVx+29oRPCsIPn6hpUVz57q+RzGVR1J5cduCx
#YXD4Sb0UcJQliZ3JBxIHTCGDDaSTrHA8aDpvawnlCvTQ3V4n5A5JaFVaaGlRB7KIXEU0xAoMweKJlYICDq400sgSM4cyjLtukEDf6PQJ9sPTF2Yu25/BeyzjxpbaL6VU7EVS3vD6K4LY8qCCJCCuiTvS1bhMF/WeDgKR6+l92WTGyok3H1s50QEooay4OSnq10Uy4ZNOmEJ8/skxZHbYOWA/AeflyfdP/jb8y5Ph9/8OB3mcLeF1YPApz0E1gzcxX2DIZXkt+RoP+2Fa4Zm6gAkAyyU4QlXBUtDvgtMrUKwrUmqoYygAQtbFUCMIrbiAxXrsO2Y9cJkC/As5YcU6/vodB3Xh
#zMKIia+oJlM7HtGGR3q/HdfIlXOoA2pF+J4TnUYNA14WpX+Y2SACaQOcg+PKwseeCGYbQSh+ynwDJnh+D/gCAnkwYgShCcSKwxFblHwBcLxMMwKwK8+x8MEORTzxbcVLcBgwnIc+JhwhM4zyah0csfcvHaV3x8kCl0dJGfgi8lAFyrTbSFdbrYoDHMOuo3wdXgygCaX7gT2kkT5khTc8A7y8jdEcXolBi8MD/O9FaOKGqRZS9wiLxjMPlRbXKtrZFQBiI8KiyMK1b3zrZYdJwSYCr9J4NnpXGc6Y/HrKFH7IuAdTu07BAk6W9awowf1jYOsSX4sMMPqg4ldjvO/KeclYEHsN
#6XXhjRk4JPLEuwy2tcV4xAUmRwXEqEaVmtLzeWncZwYKY/CGYyiHyZ8XqwVnoBi4KkBhA4oqBPugfwU4CNxgS6UomNbaSufgnxiKWV4P6QRBWHK9rsFZkbE1YT9N2VhSXyWr17mEFzPjXlVi2jElZ9NKWGPIIugfajbRLNCpmORP4RcS5+iJkcnKIqvY3SwFkizQLlYWHGwgB2QKjXetfc/JkL1QeQiewfaFx0jQrQQuNhl9PnniJp9xmBxJ37NsoeouBZfyajfkQMdfCVnfPubIMYoZdlEYk3fwe6bRg6QtHQoj09zk7MDOx7ZKwQ4t9yWMKFE4+Jm1dWOZafEqH4EmlVAx
#O+LEYgvF5UL4Xc+PRmlFL6NN57wqslvu8RCpYwmWllMakC0RppdD7DRhxAxqrBpT8CD59Muu0N/X+bYx6gVeAm/UmA1EII1AxzMujnQC7HbLjfDASMt4xscfRFTIPtw5hTuCrXfJSRWIeg17LpOMftEg0q5Vft2igtmZFifCH5a8gfg/1bqGDUrxVTh5GHnXEw71BCTMBzmYPXCa6Kx20CwJorfWnhRLyJO9Ej4xPygmMJMAwywEPClwQKNJT1hPzZeDVypg7j9GCJtwRVyL8hNZ/5lXYWTHHehoNMAW4El4W578AikkvAV4q6vWFJzrjXyvnl7FZZ4Pf+6F5CPocV9oXO89
#zXUlvJNNo6R3pFcL49P4f6WYfSW+TkEfT7AkeopaExTmHDVbluaYqT84fQPaskTVJSMcgotF6bSlyoEZtN5eE0uMsaCt1zROkc59208XWgJ8dD1EI7tvSPHK5AU7Ki+lrFeQIKivRmAeGIAEry+I0TRvGZ6il5BnFFqF2/VFO9Ay6iNMgElBBXcTvuBoX+YyGH0jKiEqXmMlAeDuegmWLsV54RUuzc9dUTJBWVGpGS/4xxqVxTJLyqOPWM9FcSX8in88FcOvOkZPAr3AYUJvLL8FqyfJ646TsijxPZLtb3DxrtiezKL0Waf7j71fP19e9uDn+TL/DP+d5mOufh59/HycY33Z
#iBgCBv3wpPcP+d1PwA+Z+fI1WNqZO+4CpGS9X33GnJ/97wMKitUXxecRmc4Zr9+ev0YYLi8/7/Y6fY2ZniPoNu7m8rKa8Sy7vHz/6+Xl1XeXlzClZO/PkwlH5t28SnfXEnnolcqcYNvV+cfLSxREQMk3PF9KNFUKqF17YXflHTp8pNdMLQymmgWvOycOU89VCmfJJtAPT4bsZDlH60vzHmUVkEfloSZTdmjtVh8g5H+R7j18V5QTzPb+TP/otUSAYqaD16PjQ7XfGL43kdU6551fYYJDsN5vkppLGfIZTkYGB6A8ELSVKHa46fNhlo2W4Pvje84vJj7cc2ixVl4eoGGB3gCn
#5IooDeaTAVj7wiPwfAGmmksSdicC0Cy5xt8tAaoo1KYnRgRWMLAsU8kUYUP+INLWZCuhaKX+FhgmCgGQCeUbQ7afr0RuSM8uQcds2Cy5FSUNFbICZoilvE+w6sE8UcVQiXwZ1yJYFrK6Sk9OOhP4yXNq1qgKL3KP2WiZn3A0hs5yWlpAKg8rF+Qtq3TCB5EDV/L2KF/OgfPOkrIC9+BNOi6LqpjWw3dpDofJ0WF4Tq76kRwvPugLCvVcZdLaGAvsLyfdb1teCP/wolC6sWdrKuKRLzJoSQPwPeEdttjb3p6YFfbYZjAcQiC3eMWK7hCCpSjpOmB81xYMEj8toSAJ5aLBVdhk
#StjHzrFqlIMhvfREW0PA1oevXxNXD/3NoRdjb0xIx8CPopUjRXHI141029JSdgwY4Z+hzvK5n8KYwr7xj2OjzRxDZ6Pj409rmbIhAk7Itg1qqw30xuCN+xTK1JUFLZ7jpF0Sob5/4h+fYLKAdWyO7Vh1X7FXv9haWQQqlDA0JWCDMSyQkjGG9bC3aZVSan+WYNcJKH3X6fQPr9isvRePk45+WwLyG1io3+iOrGMw12UQ9fHrFB/4rbgRtsw/5MVdrvKa2AGDzgPCK3KcYGmjkh7DIRLFKaQfBtSisKmg+G1lxXdVqEcEdOuCFKho4EmrcVJONCxSFeIjXAG7a7jplGkAC0fK
#Uucx4G2iwg4Doc903coQdS8cDBjhlEOJCPMS00Y3YMkzUdBuZ3ap1iTNsTDQqoKRVti8mKDbNfGqR0Yf0gUAcyTR6haNUDeP3DxXIUgYkkzw1xrTcKDdzQg9NVaApyIMKgdT+XFaU1NQXigMFlPK5AFOXe2sDfUBHYEauTtSUFX9v6wM0flgl3Z2gNUqarPKJtyiCTtzZJojZIivlQ6oosVmO0xWJ8vgtVf9E9YHRQJkPkAim20vNzyGg/DxdNp9j0Lv6nuQaTc8rM7ULznfru1cEWkGdJifgRDKJ9qM8vJOOMLCkUCJD7dfTmKWsQqxHdi8wmqp5fTeGwqqzZTRIs548aal
#/HJubzxaXYufrlmjgQDRACG9Gpqk0sZ+sULkKFzh+jYolm2q1+5F929wEDz6EnwjVHB8jpJPecmxoMZNyREo5+rhy6KkFK+pJYqcijj80WXflWnNB7JqiD2mw43/8hSgrv4R7NEx0HaGj6MTe2R2pQYFKd2vRGxdT9uLYM/9xvzWe+ScZcuy0hSNBZ8jDL6p5HpbbKFG6ux2Xer0Yii7H7rceRsRhJ8dLGkhewKdW3FDhIa7Wl7XJed9WR1D/nu+0i1AsKHfAD21V8Ev8yPPu60Vp50tqhwJozumtPB6/ukLMLlrKPh4aS9f7dLtbwKuKd1rC/MO2xcdDGD2mM41Ck+gNgKr
#G0t2E2SiwRjjiUgJOPnSwGsmjmkYiRSCKEwETxxcrjsculAkhpDGOpFNFNphr8W+rBrCUvWyYasHeiNkJT8FLp1xPIkTxbhOUaIMUqMzkU5XQ1fHYj5PUuq9pzet9jFpTIticuGfmq2ajiqnGl1WxPmjfMw+kDCe5rSXxt+HsigFlJysfPcHHIv6N1X7Hi5Ao7T+8MqD/NGRuA9MeyhZU4WztjZYLIm+W4RNAiF9RNWURv7m1oHGoc75xG/G5HxYlfBPLW5Dd2RMvZVU/Yo5EnGZgmTYPt6mI3tOb4WTN7QWOOfz4paTWf5KOC+qVwAYXEQ36bssvUaXl4NjgwinhtHrFVNo
#TNw+TdCizrTPIkhURWE+u6LJ62M30vj07dmw1WnQTR3sMzqWJVeFGp9U491/qZ19cZS74a8NHUrSM2nwOvCj21xI7Ia4+6QCEjoA4yPdVdSRppiAfM4L5wG1Xfo7g39pcADw07SBqH3neQwnMvz9vOsLECDNqChrSZlGGzpOC9UdZhZ5avUVUTznqW70Qp58qru6Iu2N6hMxLTVxJD+5Q1xDw/QNKS4NEtXrYkyi/rEy15NgUkGbjFLQ2KXzzZGkfQrjGjVJd3ddA/4/MEsco9FgLvVy/ArLDcZKmvVT4Qg5nTW7mQENHRM6U4Gt48NK3mGmckNhXdg2Jbt/5sYAIXOcIuGv
#V7LfUIlvuTuyEFlHv7v6G6s71Y7wHGNg4SrSst7ZliqaceSKoBev0XidyzQE9eiO9dJDVXOO/9+hXrdc3KcgVRxWspKBsCcuERJgYW8ynHm6LKG4AWzO6ZIicoi7CYNXMsr5isoqcHTk/HdlQZVWanlWYwlPn1aiWyImKX2dYP657FTOFQuYdgTuuLnB3mGZbmqukd+iF0o2W3mxM//ClkitfLQUMNJ3YaU6mm9haenTquPcMVP5fuxaB0y9/ywA9L2Z8SqyLflwG19iVzZ5KKXsHEh/oh2gUw6sUqdjujhKB/vBWS51uyWWHk7Ec2IKoE1UBuLnAZWZUsT2mive7l/x6Skp
#/ETiUUFnpOa8NeWVX7wIjMR/40U5QXcBRTMUpQNt6iRxGudo19d2gJ40t67d1GFzVw+LMLKqQBD1T2vbdWVebIz9RtS2oWqjaDoqg2L7Kn9iL4piv4pXUnn3pEQq9z7ZuLFSAHt7Ob/bqgJ5LdJUcskuM63ULTtZUaCEEPtRF9Wo6+SoVETfvtaMP8wiUbJKpI6Uf+gRZMhEu4W6FHWZY+IIzEs+kSUZ8HbGpzUWDDVjr6Gl41vndeyOEVuNNzSe2BXpYbcEqAZ7vt5XSK2Q5e44OHia15dMuyttFfJR2w4CMWzjxRHKLQshxs+Jv3tvAWew54nqK1sibqrzXuDium/6j513
#iWcoSsKFy2a/6T4MvTfhVT2z0pWOSY+PR9g7Zg0OvbINQrZN14sWCl5yQJSKqhu4QLYMwAjheZVSATuItnVi4Azv9Cux8VhIZzEZBg8WJb8F1Vyxs+KOlyOsPRSxFp5jDaC4r1JIUdyDlReWnRlNyd4o9uKiYAs3wqDaOem39iJ/SG+J765bPOGKENn9YENMetpN8lFmzGahHaQhUmojoeSuJKvk8koxULny/h6xjs2XfQealpd0JOE1HfqWDrtZaqBMVLqfg226n+NcRfWylfLWYTG9Aqmrvn0k1C9YFiPry9284YTKXJIFFldHc9boVRHEslhCwthYYdh4EcGD7lT7ShUJ
#v3MD+x92S0Zl52nXXprzwIIIpzhuK6XtVjq0LHRo3b//1tho9g6CC+Ts9cP7wW0R8ztUS7RJJG+BAf5x4TgtD0TAN74TsPXG2t0M+KB9WXm0b5ZteiBRLRha7T1oGHSuPGtxmeGampv4xWlbXEroOvJtCm8aO/EeUGnjBw62J4rqHHTJoZfos0a2tD2Ub38NY6djV/reOsU+D6oEalEIZLYkiB+rkmkirqrRH2n/2yvbjxJyS2JqxaGXDCiqlur7yLNJKshq/6auRWzaHmaR3oiLykSpcrg5NqBUU+QCy4dtWwpTDcbvsOU1rSjWnVWumIpYH2zgF+Kbkz70O1RiOPLzGXHz
#qrEMbwvGSqbcmz0uKxpxG+JX4bgRuvhuhE+1+Z5M9fEz0kFAw/4E6dPGkRtvy1Sfw+Z7W2PDv2xCm3/ZJn4cVl1vyjaKmtbcIDgSsH9S1Id8muZxQdPMDg3XAGx/s+fWt8h5S6y5R+7oYffIrfO0EWrTK2g6BU3sGzkmrYQ/S1F2LL+f8HGWlLrAn5pF1rrb/6Ss+bgoy+WC7jYp2QyswgGfUCmYVaGj2wVFHZ1pU8Rjn62MK1gtgVLU3kdNWOK94paXU4rJvz3O6x+e4ELXdF2uunKF8mqiSBL7YGhbeNmwff+m2q9Mjy7zCiBB5lDXqEfvasV0qfp7LVl6a06hQmZfxcFo
#eTZN0oxP7Jo5irRkXFy5nqCPX6eUVdVI+MD1H3M52z/ff3N0cXTOXvnHHuPxmkRehI/6wnLSQAqDsontZ/EDMCYuGA4XcgTFhbzN3m4tFQQsdEzFidVoiGx2OX17cfb2wiqwEO67vPV+Q6++r+jvlQPwu/P9YAOKLSeVr7Hw1Ro1zdp2b6a4GUf2YtmiZovWxPAeJoSKoF2meECuvneeq2SUfLi3d4H+Lm1E4Uk2dMnN/pgV16aM7YRu6R7Vq4xXKPPzmt/wsmm0vg9gWtBgeS2A/LqP3dbTKwlxLAPaDg8/t8DD3/5tDR7g4f8FPIhDHb3JxVhtZCBQwOFQXitOWpyiu1dN
#rZbqY9Qn3RwvlGajTS2SzThQraJbGlWhp/NU4n0TEC51v48uK0wTvC49Rlhc1UO6QImcdZDp2/bUNzc1e/LXvzbZtm4Lo/90XeG/3RV5b8Jb9+D7ED6UYi1pstWm5F9qMVOu508LiDYFfMHtCOJGa22CUIaWaoSxE5JVCz5Op+nY06KbLpFxoyf3itjriMuWYXdfXcVuqQmV3y+Oj2FXqGk4InXBSAfz/Lg65NWYA2B5HfmzXIbeXr7SzOBUrosCKCvHtb7M4cUyxZvsRMsFmpbCIjGdWXTVBAVdYP4qucGkDthtd8LWEtWSJuODdlGnK2/57HWar8NrCOw8yBSxg0J/LPnX
#+2+GNBF6P3a2cXmpkfk4wgT+YDP1422Os747UaUDzTWa9sVsqvsG/xgK9XlhH8o6B+YU25JNzt+a9QYc01r+rUTdWTBUcIHxrm77LHRfgZ711rSdk9iRTs8M78pJmOk80PAmMq5zvaKUK/AbugVrhFEkwv4gxnSj8w9JJtqMFrlNVF0sLwPo0ZrJSMGFdwmDGyx1gR/KGwvENN7GWCxFjxd1RpP0QcFft7FPgvlQjPA+nOpdWs+6j3ejwPQuH28JT6C812hcTxbrWxY0P21K0f0J+cn70wRWJe1Jc8FT2GHmDr7y5duGsJ+tDd2/76g+DylCcoqJ/PogZ6Qf1VXDLzbco9tw
#Mp93/bMZv9u0sQ5rqyIzESM7AyWefgTIm0/I2pNunTFnxm2PVfxUtQj/+rwQ/PGyBnaID2xP+/vQ3/BAwA1KSKA57siI9aUOD5IQOkL+VW5KDGxS2oq1xd0ZKFw/OSvujvtJhfQ220VqkphZFC5pUty4BBJIvT+8KN4uwKzQIQF5W7zk4hBGccZaQikmicPogNQA7UgBoabC22OBt8DW7vxrh24Z7PSAz9J5t3PZ6bWEyp9/S/i0PekOAYvSn3i9YekGxhPP/xvoKKq6/0akUVPVcrG23JziDZWJxFZBpWUm/g5fKePmVE7ZV+HqPnsr2juMvsTBJ/hns2WD8gb3NMz/xs+o
#Hxrdzjt4FcvuhLEQSTjEraWNv1FM1QLBmxplNOaPJi2nF0HZsPfVvlSu5SVyipztrpFDOqtaFPz/2DLDmjAMOP4fUEsDBBQAAAAIAAAAnF3QeuWyxBYAAJxwAAAmAAAAU2NyaXB0cy9GZWF0dXJlcy9SZXBsYWNlLVN0YXJ0TWVudS5wczHlXW1z2ziS/p5fgVJcJWnXUsapuq0r32RuPI4z493YcUXO5LZsb4qWIItritQRlB1Nxv/9uhsvBAiQomwn69njh9mYIhuNRnej++kG9/vnzxhcw9Hfj9+djA5H9Nd7vkiiMResmHE2KqK8YHOeLlkSrbJlwaZZzqIkYfxzLIo4
#vWJROmHTZbHMOVsKnovhM0n09cFo//3hyenhu2O6cVjwPCqAbnbDc8bhP6uSCL7JFnk2jRNOFHHw13waLZPC+XGbaOXEI77Io/GMHugKJpDZl8PLOGVE5zYuZkRILPg4nsYcyPI5vFnwIfs44ynRWgqkg49N1Hj6oW24Gws2TniUC5r0Ik5ToBItFoJN82wuqRsZqanv53wSF7tsVhQLsfviRRL9toom8zgdpsmL2zgd7Oy8GC9Fkc3j3/gAbkyyWwE3B0RpgJQGUtovlCxP9t7vHR2cHryXgx3BE6eKSXrgJMKZZsQOzV9PQQoCfgGWk9VQi1Tohy+TKL02TxOty2U6SWCS
#pfTGebwoWG9PCF6IF6QSL0pZ9/WCH/zP3tHJ2wNbiQYjze6bLN9Lkg+oIBs+zgbenFlnf/d8nyT4luSEfHQU3XcfTk8+nEpdHq0EzG34U5bBGqZDtlXkS9ALWHpazpyLLLmBuSrlgkVGLV5MYIwJA0XH6Y9nUXrFGSjCIuc3Mb/lk/9iGfyS38aCs61plAjQp9NZDqsoadvKq5V6HKVpVrBLWJIMJDx89vyHZ9NlOi7iLG2e/xeayiLKoznr0b/xOhNFDop7seVL5xXrbMlF25VrhupxTrTPy3XrEKm+lNrHPC744JdMFKzzA7Azz27IttfrvHEI0viHQ7UOz9n+jI+vWTwt
#ldFYJtm9oOfg994AJdM75aIYkCYP3sboLBL6w59gv69kUuX8IM+zfJd9SKNLqfVkuhaz256PmMeC7J9mpjR9miUTnnfYAFaBX+W4XPtZAtN8zydm3JyDy0vV8tPdOz3xnzksu7JIW1A4niMten4L/4kzHdGCwurB+wNc+tdxzsdFBn5ygM8cR3PQ/D8BX0hJ/rW3WLyOiuj8bTaOkvOTaHwdXXFxfhSP80xk02L4UXqXodGsg88Lnsc8HXOU2afx7X+kO7OXxecVv11JMvBowTslb8K8i1wKxeD+LE4m4NPnTK5ZdRoDWow9qd8jYDgtktV+loK7X3IjKfRCIOCrWSkUcv/S
#wXNP14COZEwsx7BHITNk03QTlusAt4NeqTLEGqx1aCK2FpVa6Jmi5X9+itM3uIidrcoQwzfLJElhRfq2gYU81xptrs6t1C6pYY6e7SUia5IUKZu9sdkbqRSj+sURzDoNVJ7tG+khG6CG3B5OkbXjrHiD5qgFYzyI9ncn6CXFEPUsilPxN77qdT7OouJw2qn1GmfygQvthVXQc6SdWygMUbtj/aoGvMf+Kko992GU16wqRA+0cZMTwsnFBZtkXKTdQvrNlm4ztLSODApYVlfzcLeAAOREzlEJHJweaQHsAYN6yg6dY347INcQ1i/67XS1gE2y1C+QFoje9RpFtmC/s3fLYnAM
#9uUMYS+glNiElVqjpYfLF1L+TsWk8BpHBfiOL4FRPkZ5ii6t8yaKMTLCjUUuUmijt7Rnoqe3y8BjfBoefB7zBU5teAT2DRbS7zjD+XtKwOr3s8Wq1DzgZeIyUFGPtv4sqC4P9GZhTybnw+HPGoNULE+qUUadK+tYZLUI1cjPQGzPvl+b5lgD2WkOw9AgkXlNXVrzE/g6ATGjjBWXeQ4bnRdl9KQZy7CHNrhJPJ3iZqcjKqKlV7WPmQfEkeNsEWsOvRRG5lFxIVOZMo0hStVUZvNMBqn8GiXxhHK2AlwkPeImFtaEZhH8r0w++OeCpwIt+JKDHCVHsFZjDq4kvfqWWZLScPr9
#FNifLnHuVrZUkzoWZmMd/tukYEHD5+nN7tt3+3tv905OXu+d7j3m3u0kG0+dwa+UZjo2AyZ4gyZFBkPGPdneLM1szhrrUkWKijjEBr0jGDnCHal/0ZBJKulvf6Vk80mkhjputpND12RxZMrV75sJIv9nh++GyOvF7i4E1QfaM/YCrLNBCipH0nrEWYBC4UQipXnGxd13UlsmEZBpglG+D+r+G9hN5FKNqtbsadi3CeApVij5/lqhO05DKmoZP/vBc1UE/qRMuDm6jhcLPrHQzuDEvuiZ3e1COCDch2QSIVheMnK5Am34p3YiQEas5pdZEo9ZEqfXnRYqYOYA8TuowWiRxEXN
#9HDaGBLJN92UoxRYg2UHxCR9yHt4M5OgswyRUvCZoA6XsD8sF9sMcuNI/cGyacURF4InU3abLROIXOIJt2OB7DZVUeCwMuSeCfDkno5BUYnrQUogw6A0w/+ZkZcH0SMPIHZgA35bimWUuHS3NFu/4EuvWA/NCudMf69xeH7G1B/ie+4Iiu1NBjDr14TjqLGcwcia7QEH/H/dOVbXslT9X3l+mcFu17HqDgELjhKU9YrNMWVTq1+C9iB+tewpBJx84uZYd85flSzE165FjOG9pV6I8kjlSm6jlaC/ZXStBkUmcEuP5OZvShxZygXCxDEG4CILjHnNOUTjEKInMVCQ5FR0fsmJ
#BET8tyAo2ES2ZdAN9m1hzuMkg231FtRsniGsjSSG3kCwOAmVa16xs5+T7BL2hd8iykr35Q+H6TSD/eowvYnyOEoLddsnJFk8jc1m8FpHsPaFKYCE5UAjwAHABtSrIIhhFUTvUocLeKiZYUoLXLF1hglMAf+GGR3FKaQ0S59FvEhvicMhKdmAtIt1/wHR5c7Oa36ZZJHa7n6ieQ9655Mv/3n3Cf77l7v++fAyut7qsgGsS5A+XjYzp/kKXKPgB5+jcdHbOpK6fLZzsc26K7iOjiaTT7/8Mp8L0d02iwY/HoMmwZ2znE8vnNn2mwd3nh3uTSYjPs7SiejtwItXhb2cdcL1V72B
#aJDCnXfXv6NGeKPRRQgxa9dgq2fxMzzNJPrca5Bgv48r1akbVfu9V+yvGSShAZWssPfMo9QSRvPC7QoLdXQdiIYQUdrk70sV8aRBkxmaneA1x5UmV1GVVp2ZbuDnlfsMuHsR3UjUrSL5Osde/ivg3u3AsYyjp5BBQigUX8H8Eg8N8Hmydxn0t2MFQUqYKhb0eCCQ/DtPkuz2PqBrENLQlwFcS2hVB1/hpdwAbb0rFbwKPk5tPh46j3tpt3l7rRaXAZOjxq1FY2GMVaS4FiXOm/IRO2xfiw7XxuJtcFNXdTsOTkpJzF0tRooPyfDHQ86sQRxDidhVfEOAZD1o+l4W3iVlj2jF
#8lz4E8lizCXjGoI+wRT1XYmfZDcQ0psC/g1u+fgDaECx2mYgw0RGazCqTEss6FYlAQmCRAjZMdiyI8njTRwxD48aKmzRrf7rYoBKPFz2/V6AKsSoc2mDW4JYrnhRTp6dRAJxVzknJuEZnHA2jwupeiRhI0B7eiG00EnlwRbQesASkBE20Oywzl/5dBrC8lq+rkuHDozV9K4FaAVaHxwx9S3QRT0AMaxAX/Yu/zgDMxktwDp65i0nhFT28A0BUcuI1eC9prKrYfublF1dZLS+Atuv9R0Hn4scAlthMmsyT0pmIs/M0bzqfAUFyVhbKFaQjIFR7u+eU2PM+fdaJD+ca0EMh0Np
#q7KJwLgvomS4WGQ5+Vnj4LrL9DqFvL9LmKT2SVh1JfBMZgKaDAcR0o4GD8FOk/rmWwW+wuUHTwxr7bIFxPYNFbjWhj02m604KC1lzVu6Rcto/ytMfK74Z0zncFl63vuQIvX+e1eqyHm/d/aP8/OLP/fh1rlWk363P/wZorIFplvDMiVc7zuq7IR8iFGmgIl7BJoKlOXmu6DGG72ZVGNmgSl15Je/tzVmMY1zUdTvxXIcUPQZbiJmD1PgobECyvTcRrfYwr/UNKMJoSOqYAi7rgKg5/BydA3vyBhBEUcsFsutaiLDho3BhP416tSyyFFKybQt9EPgJKJ9JXoYIUo44RoYxEmp
#GxD833IrXCYIAau2r9iPjTCHy0g90OEFnmeq3ATTBLMGPSiGe8sim0sMB0fSTtpElBeeljp4rmb59zKknfGcD95d/hM8HfvCIDqVW08SX3PWrc3G/4SpdZfdWZRG4Gs1IUkD4u8xT7ESbD2merecIbGpil65a28loehUrqIMigjU00FRpXWDanFbKYy6zlY8uFnqu1J1quqqEq6s7io4mX1U6p6lqrgGRMrmUzEjPBoDvcoUQAOVy1bQ9bDUTj1yRASVXZGNIZwvsX/kGoPPtGqf3Mgk51NC0mNj4kRP9srqscrAdZzNwQDtGrUzU8+OX1faS6TCfC1TLiFHybhuA+zVuZRB
#xRortPvhXsG64oU1KP1MCflbHk37bAAr06JKVFLAoc3uYRG20vItEv16cL9VoXZtQUEx0aKWYIthDVECXy3CWAotp1UrAsuJ6d/RfDd3F4gMiCLgNZwsVCa2YpwteKvMNtyQ5iaERC0YrnoZ9xyzfNATzOOaXTDT7kz6d5QJirjErGSVXU3iDVY4ZX6IYcm2LKl5gaRqZ8MeFnxD96eDOwG3IL2FPNXhnNfwTnPo1DiJMJrY05Jxi2kmmED/JVQdFPekbcdpqTpezjGiJ9/lx+IoXxOAS2ljAx92IOza02bWnEKRuK15r0KxiYrIaYSuRbj7YGKare668Kgh2l7jU3Wr14gX
#PYf5bWv4kBMu5Wsl4PIuVf4cYk5zYGKsQ5aRv27qUmJpft+r8h2tNweX89/ZiCdgGDp2AXcI4TbbCeDRoR5Tx3G5rwQ7JZ/yeYGweP/oXebt1rFultWFdRfyKxyuAIX0w3cTS9POGmS1nF4ZPgnniRYHKcIaQNOVe6wK/IJOL2xtDg/lRNaanbtkdctG9/WxlPpXyavZM7BjEmdmd6G1NjFjuM/aokV79V07Z1UTVHsSbGzYf4B3qg2zbIwAch2NXEgYA3MVtevXRVH72KJM6IGOOVQrMXZNrhTUrc+olQ22NMA2PDqOQE11RmRadbADmpou1duySGOwCMhJqZE7ToXsCIoK
#w6a97zYXqh6Q0ZxdXGzVZzI6WSArVFrj6FddNmJeLHMR1V7Hc890ceFYp2te6trLhaIpMCgjRIQgy+pJigalOMpuCMcN9FrDzWjKixUtL06QYmQCjOXAlfhYhsVKq/CdOkU6Vb9Tag70JoHAWbX6yMi5TI5jmc9jSKtWArcE6nJXQTQ20kFyrLCXsY5K/bOg7gFQoibVT2UDunKl+5oIKHOVDoVXqtxpNiJ5UTn2QTl0I/gqzCD1fRhaels93QBEUBZIxG9jsTovLNpOq0XPbib00G3VTNivsqb7io+kS5B9fbpbilOdTHVVWXpGcM9iWZRLpCw/slAUxFCoro83THxb27Vo
#uHIOWkmjovzDUvOqePXqq9zMPtXSsrbuI+HWGDah5iL7ejKkjQFM018wt9hernltmd1J5q1hG1J6UkC0S/swhyp/y3qTlczXeQrpnWoO8ZCLWuM51NpKoJbUq/4Mjw0uxClQl0dNZDlbbjxRnAiJEdbwhJVuhZyXhayInYzkiQUVFSE8R1R0wWEbBYZ5eI9q/y9UHU/m6arxAHN0iJsLZHzCETSCAa8MM9myGGfzwMmYdnWvdcdupBP1iJchotkj7TM3tkhtqBcUYMgOp1QYL/C8hfHXEGOsVISAO78FA7UAV2r5w11izxuCgjF1jMqdCLUP4cYwnmUCVh82FeSETkKBH8jR
#c9ubkvRBQgIYquMInZRghM1HJSwMD5ntQ05RYcfBszhSk80KYu1Oh5P/yiLjH4dVNqgsLJ4ekrfEea1Gvfzu5V++2/lu59POy+/gkhuke8infrqPuvMHTvu4E7IfALcynpkHwjqvo4iHHBgJehSvU3Mr4Bu2yEA0g/lbMpHyUY/l4aE4AaeBRxX0Lt9cCnbHdM+91oxtToyQJ/Uyu+cMORpMYO3AcytfpMw5FBNbZ1dJBV04oiqktvl2ywjscVCvM3e7uvjRT86tyr9RJe8htad5X0zQl97YpBhO8ygViQxKBn/jK9Y181TmJnv4VBdSV0e0e/mVYD/2rC7QYNteDYzglCvW
#65ezfqE+gzWyWyu3Jpm1ltdxZhnUOnn162XxSOe/5Kbf2P+oDlRIs3Kl3PLk1+MJ3nEIG8ldTllN+CGCb1PJ/P+ihOvrslV/+FQlsqEb65bfervvucFujVyfUwLgBN0KStE7m2pfMnVAbppkmUzfi4wCYNlspGt+l1x3OKgm3ucaCcxSGMKJnwW9iNn1kO3h9wlghxvHiCrqoFuyMo9WQJISHAkEpCv7o3RqmFj4Ebo6NgjkYszjjnmMJ7eJ4CW34M57WF2ohcCIuhcMNfAYUPsuA2PdT1WZ5eyOs+JXiMkxf76nibuYUwlptz+V2mT+/ggNmF3bUNfiHq974kDO3EIagwWI
#lrRd3byrsrYxsuQeTjLknjMl+DL3jSROSg1HZ+xCA6qEpUUpfSrBgP0yWsbSg86To0tYDUO+7rhIxfIc9MqPhdcdenpC8cL9IwX8bzWC30J4Sh4hDUXArr6FQVHf8B6o5D5KGSC6mXr6aUQN7mkDmw/UmVLo+qqrWppF+PMr1mE9eeyE38TZUlhtqtewNFQycvI6m2HaVfr1h+me5J6waZ6mZOWrd/3ZJwUrBz53aSOy1skcF21u1SFmAaAEj1aoQ4SSZFdXfDKI5YEqCSoTnQmk31cSVcyaUKI/CpLaiPG1eeZbAXBrjjMEpKuRMKkrtoEgOPlhdPD+GJZGxShVj/G1G6N8
#uNU9U4izx6JaMKmuzMhKrcsvwSq3sRluGziYWVndqqDvY8j6o6NlD3YrE97sU9a5ZsD6VjWRsasf+hNsIdQvzv1O0iGlVaoBhKg541LmJnd8SRs/DIMZiiKsTi2oihNkVvK7JWnZNErF64rIgSq1wG4TuWrxJhZWU4VUpFYVM130p9aCMtyzW+OVHoGgC9PgT4cgzIfuyoUFH0UbX8KnEDMmGAOqsyr6Ex1CxTTOh1ucFl+nPifLM/T5pKfsS/HDexUF87WmVT1lzae66x//ZiWQ8NexN3PGT7iNEk+J0ScC8QyRDFl0D9ebMvA2+av+zbTWyZ/a+/Ly28tBB+6G6f8O3Zzh
#rEZCVTKRlOJA2Ai8Oojn0jSdT9ZKwm2W81fuEULbrhJot6kE4SBw1fZ7PMEWyTNKgqP5FJy67JLsdps+UFR6zRINREcoz72VNvTkOlgf0L0air5Cn4FxO1G75U7YLUlpG4bs7GuHPtZie42mSu2qzYL3rm36DqGq6E6H76O0qJYmq6/anPhfZmw+n+5naNajvpVFrsC+HtS46Uzboqhmtk3VunrlsvW+PVJgBg0hBawZK8BfXX6CGJZeBFdN61jfzGR7lpMIeibbRfR9e3YtR/8cbqtwZ7PR19+bdvGgw1s7l1aoec1QVY2+TxlYXzXlYMxHnDyl6Svia4q/91Dw1ooeUngP
#6w3ofcsiMaVlamAFq/rj3zW4W1fbmkpKLdf6Wwoy3BGymSSlDOUuURFk1X0+aim17eIExBvepPF6bs6ha6BD/T9dKdQYq5bY4FmiEif7cPNanStPA82J+OlKoDYOQe94PaQwVqNSwXFsP3BqA+JWxqNmqU4PhFyBg5uXnPvfDKSpba7GeLVWZbxa+QW8NtXotV4BrzbfbKwLyPD61hKqN3i8vobRrw8L6yVXZ9p+0KXECLviMi3ocO13jxB5OV+rqYjzoW05OA5G+viroHimG56f9XkcnMKzu2f/B1BLAwQUAAAACAAAAJxdi4syx4sMAACxMQAALwAAAFNjcmlwdHMvRmVh
#dHVyZXMvUmVzdG9yZS1SZWdpc3RyeUFwcGx5U3RhdGUucHMx1Vpbb9vIFX73rxg4Aih1RSHIbvYhTRaVZSUxEl8qyQkWXsEYUyOJNU0yHNJeNZv/3nPODMkZkpJop0FRPdgQyTn3850L9frZAYPPYPr72fnF9GRK3/AzyULJOJNe4scpuwki75bxFfdDmbJ0LVgiVr5Mkw1b+/eCLaMEHr7h3m0Ws5QnK5EODhTli+FkeDqejSdsRtcLDkMmsziOklQs7JOv2LFY8ixIL6VILpJo6QeCAQP8+up1Bn9ZyO/Eb3UOU5L2CIUt2MxA2CgWCU/9KGRpxJIsZHyZAhXUQ7FkRJVU
#8UHte+4H/CYQdQ7DZJXdiTA9v/mX8EpdzmOkzgMW0XUWcylBLeCGPEwjDg6e/XawzEKPxDkJ76Nb4X720/XHiC/EYiJkGiXiPUrylcjHPOF33YLT1QV+FyB+95SHCw5Pb3rz8jb4xA9X844ydr/9OZKRRJx3DDuWFDq27uwN64RZEND9njJUR1kTHXUGzOARf8m6Whbmii/MqbvW6WlN8ZPfd+jKN/orAiksOoF/K5hD4fA363QnKznrpwfT7EbZpPuyVzyI5HJTvXp1Is9AkfPk89pPxTTmnugWlHomffyk6yR6YA54jgd+JXIxD+44/VMRlSh3DpyCxLe6sBVVDX6K1+Fl
#uCVTmKO1dAaHmgr9M8JqVniEYsqd2R6qesw1XM/MOGBuxf2VcDgA1q+3gokyAwJKgRu3YsMgEJmfSuat/WCBVyRbJtFdCSUy5LFcRw1gMtV3rDyX/B5MlLNwkYVMeSr6zA+9IFuAu5n4E26K0IOL4MFMyD6JIbMb5G+np5bbnWiKH8Qm5/uk7OxYUudJk8sLZ8EWb9g0Dvy04HnB0zVzY/xbHB/gxYM8kN0QxLGp9HYHUeEEIuuH2tyvWKdr8+hZYdVJoigFG4CM70Qp4URfdRE/VVRZwgww8qrSqjNt5VTIbMlZZ1ERFjwKHMh8b6oSTeleIdNuKCgJ9fbJC1q5gbgXwVNN
#PIOIawq3EQ+PhA7HBWRpHoV2RO2I12GqAql+krm5Awv/utPSdob6O3P8E8Ih5JosVVf5ZaQXGUOiNXiR2uxGAFwKFqCLi6OUtliLvTUPV2LREgAsdCk4QBm+19Ll3PwUiWt4XthZ384H/7X8L5Li6iaKgnkZHWNEKkxlkDPNkrCIbIJLTDREizPx4GpIdqYbgLa7wSgKAkG6yME7EYrE9wbvuVxPRZpHugNBr5+e0pVRdAe6iARy4DwBoOTBySoERUdcClU30W7cW0MdJr8W4QPe/IcR05/I6VamUIop5ayjpYZWhVUPffAhbN6wURTei6T0x6f83lsoFEeqSrj4XQGPTR+v
#26SxY9lG9ZinvErVFMbFB6os8FqluGs3lfZSGbTNYCrXbIuVLtZYe+wn4NFc3CIii6dcCDyoxRf1MsFcesrM5XoZaQeEhVA95kKHo5C8DMbBcLEwH2runA61eb0oTHGcYIsM6p2HuYldUxP6q/YAsYPgs0EJDaKlD56EpTZh7ctdmHeRiGXgr9ZQtgH0QVIE0Bqy8XBj6oJ4JlFXKmoBtP1g8R0IpOyVSyW3o1Az+FwNgyB6GN/F6abEhS5cV6PK1XzeMWwke0apvyC0/p9AjDSSxZbPzJJ4b8ckt4a6il5FAaN5d+jHRttA0W/DSlw0IZQVlOHO+w/j369Hl5PJ+Gx2fTkd
#T5w+Uxc/no+GH69Ph6P3J2fj4uro43A6HU+vJ+fns+IinpuWj2hqo/OztyfvnG0p1rbXk3tzyO7YKCAozQ87XUPp3h+diokOH5/9haCURGW2/4A8b5/hE6q80uxXCI0cSTsIFoXBhj2sRag7igXhNFy7EZB1NNzEhMz1BqZE7OYWhvwVLWmDIP6MgaxYaGI75qIC7PcTVbDa1CXZaNSm/nzXrqK0xCP2FfqsrW+OXrGmuA8eKj5QxWv/MZuphSYF20qFLC4WKtSOUCoNxl8yHsiucYqu91kTmPoyChvh1OK0F9oKCZoArkVPYB1uO9OVVd1CpcK29jRnNkTKMcohqq+pScHc
#j4Iv1dE8efSdN0yDV1XrP0omhy1HQ7sjqri2JlThW1uiR7q2wb6TBps6pSUdRCYUqYJOGkwcIw0qiyQ9eJR6tl3zmKgC30Bdf+l7SjLFnMMQGEC5X2BzJKPA3NxQCcix7Xg8HU1OLmYn52cFp8+Jj5Mmoa8xZS6E9ASARZjibBcDXVALl2YbAjwVYwNGYwfugmjjBLoXdEFfqEpwQtLm1k+YFF4GzDZEG7dhUaJ4ZWEiAo7UFzgWABVlYrBBEm1wpsyJDmkaBctHyQIe59j8+Sv0KkjPb1BGNYzeRWgEUgpCL00yieQ1KAMSFxR5lq6Bxr/hrhcIHkJBRZHCKDcGYI9eaCFZ
#UKn1XkvvCb5rum2N4h29eXg87JcLisZRumGINqIU7VzorijNEiFOluphYyEyaVqIVHiXeWIBFrrxWASgilQjMQBP09gHrXQWquX4c+ZyY2CtT9XsL/Z5LcBxuhv/mu8MrrWe7JtFrzBKgzTIinUbJvecwCpFgSCSyieU6WiWqCL9MzYM82CmIHQpjmnLq9N8DZGvXh19AT4Y2rTlKROlc0vwnFt9cB6LUJmpaxi9zzqQGsJe5qvBHpVGItbORDkF/1a261V2IxATkL3GsGeQaORVL3f48gihzyOSmI4R6GKvp5zaJtCpbFsta6OkS6geCqyQSMn36asZlRA2GnyyaJggoUxm
#dNIWuy3jw7bwURFYj8zaOqhmB9AJ5IC5M6UTtHzo9uqZZDyovNn0ZG15QwbV6GwHy2AURFJ0e6aXSENbwh1gkz/yRKj5P9ssVRuDdnvpik67LXRomKjWv4G5WrUrUaKLr/WCimK79fsoQzVr8qrnfbrmaTn/IiASp6e94lJCqm05tlpxHGx213o7u59U5w1d25f6xldf93n+5q+KFbSGwgg11V5/NWq/eYd907DOHMfMyd0b9RKxLRytajdQwEQm65bC9jUS9xoQz+Opt25efbzlfoDtItLE7rMSaU7JwMFMxvpgykJ2cGgnguXeE/Sbg8GpkJKvRONmpKEt+Y7den2t3gnx
#fXeAjSjtxr9vsW7v1BvKnGWOqUZ/2y+2QH2Di1nFq06yHSRF+sP8s3vbpK0nNeCIhQvmssVwb9FitHuCfMf90uBsPGMizO624UjuweaNUJWqXpeBgsbIpGmeX84uLmelvKe+l0QyWqaDz37484tBLZAsJGoTbs14lGe+pYnR8+8e0vNTVh3U7eHVXhWAqBrLzTSqxOWtyqd8jB+DM+AYACJ0Cy04QJjmMjY2twrLbOIn8lgscVRtyQBFbFhck+Qu9Q2tTHEZ3obRQ9hvZ7izKNz6GqhxJ6QyjYQyd0K5dbZjnNJkf4o/nWvLzC3zltYCtP7QRTrzU5oLltRv5JsOKs803jdn
#7o6sVSJTP7HAwnsH8SDZGvTE1CX++AZdidb0Dt16eUndhUh8BZ+aAxGhHshEg71ZXUH85qzeH0HkAuMXaIW8Ovflg59SH0wAb3i7XTAff46SRW3cyELpr3AHBAmd+WH684t5xzKUCR9HfqoNQO+1ZtEJHuhWr0OjfbSBCadbUO/12fOm/qGd5P9sJfmvvzxS8l9/+eGSn2ZB6itANab0fg7hV/M5TDDUD/zF3kbJGOYcY9uRF4Jr9g1w5bG8j2CqSzZVs1VGeuRdfcSwW79rvA29ActczU1zKJPYbsGnpNEbqaRAPrMIbTtMEr7Jm6CavyriEbEm+aq/SyRdS8BQaBAaO1D9
#RgkJ5mtDSvTnRCpbrdmLly+NXy7a3sbPM/ZBiFghA1LhpAgEHvdwFoVyxRf4sukh8amhoqGVnlQ/jK0Qi/1YBABhA9bU59HayFfbZW13BFLl00FTiPeVsRpCdaF+ZLo9EHAA2RMIRSzWPFbxv37eqf4GtGVBMSBZ+1TPomV9KY2/B+KHpp/AeF7xFh/dBI4TK5HUI2J/I6h7kyPyizFgq5enyqj0lhRJ+WGcGROwn0csskWlmutLc9Y0VpZandiT4nkLUfyc2dztUFq6UEevVNTNG072S475nAXt551e+RK7kiDdMTdQTQS3o0xtB4T06GcSRLj6uyt1G+SnHpIyabaJxVxv
#36y7OqKrQV8zTyXI8V2apKrz3GKt2laIKiwv9MtLbIfztEHO0EYmYjnXBGqd4j7GpJ9m7gbFujq/skoRwVoSNX2XA3bdB6bzcjegjVH3v8NdEsN8CC/+9JO1gCPqVx1/jmUav8zJRuoUXjdlqUDZt4P/AFBLAwQUAAAACAAAAJxdiG+qbjMMAAAxMQAAKwAAAFNjcmlwdHMvRmVhdHVyZXMvUmVzdG9yZS1SZWdpc3RyeUJhY2t1cC5wczG1Wm1v4zYS/p5fQWSN2r6NhN0D7kvaHNbxJm16mxfEThdFEBwYibbVKKIrSvG61/z3myEpvujFsROsP+TFImeGD4fPzHD007s9
#Ap9w8vvF5dXkbCL/w88XTmNBKMnZPBFFvib3NHool2SW80f4+tfJ5QWZJSkjNItJxvNHmiZ/MUGSQpCIZwXLChHuKeGfTybj67Or6dnlxXby40Q8SME5K8o8w3FGBX65zJkABbRIeGYk8pmnnIgyKeg9WDjjOSkFI/drUiwYTBcFzxlZ8fxhlvJVSKaLnK/A9Bk+N/Lk6hJBHhMhkmx+QMosZzRGkQcERGa8IE9gUizBqNZ6NboenZ9MT67JKcy/osXCCJyCcnoveFoWjCzhCSm4tsjHwIILA1IAqhJ+eTO9upnaTbqajEtYzOPl/R8sKszXIx8tXziXY8ky53EZwXNAZcyz
#J5YXUx5cmHnXetqxnBXuvfv33qzMIkScnD0ueV4E/hDyP6l/SXP6ODCm3F7h/6xg+eAcNpQC8uvhnX0M8wHbu54H1lAtF/ZjECDKgylsWYCPSfAlAVk0lf+YWcOh1o6fAneTDH5mRTDNaSZS6SYk+A9bk76yFedd8OKUl1ncJ8EprroY5XNBPg0coVLkszIGEbQ6ejld6WUfEdQ0Vl7XYR8JrumKBCd5zvORwnBS8CX5u4L+FLw++FWgmfVB2gj8GdEiWrxqpb+hn6L8LVerzt0WjkEC/dsisgcyfuqiFWkILYAoarwBTAAQtTvrJh6xAvEkwdwyAtMVLWkqQGaQD8vlMk3Q
#5ZVwPQRXKIy8pCBJBsduA+NIQmlnkpNvLCol6xiBlRFAI4+4f7jWnGmEQXaSObNgNSX7SvMMDoWQemD6LMENA8U/GqHVOmkqV0HLYsHz5C9tHk1SgEAo/wjJ5CFZLll8kgGwY3D5AlkN7c/Kx3uWAzxGrsEfLM4TKYIW8AMmAEwCpcccvsZT+ZCB86F2OaZyC/A9QVJGn2AUL4smLWoncUkRd95np0GxXiYRTdM1EooAmGRcQGIcIimavXkLM2qVqwQO6G9qdQfavOl6CSQ/Br4vWDwqzJ/H6wMja8wfl8Dk+QXw2wGZ0nzOYOCEpaCQxacwHjfBfnOTxdx+6+JlZXZ4woHE
#ubmPQOJL8F7YKJ+gtzi3r2HrnrN3mqN7DOlKAAtesFWg0CaTtSjYYzjmKa4cDBLhzyxjeRKFX8CGivS1gA7n9yT2XxKp/Oaur2QKixQ68W6itHX9WhDSiw+vJkpQeGXAv+1r9+nfuYFIYxOO4niwkaTPVYahBa7rHG2kDw1J40+WCobWmRiqDdSjSZAx0v8Yfui/yqabDOkSwjyLK/X10OHrG/oRZDvc7Gn7TtA5CrZDz05QAFbHZgLcz94MpTSkA0eruQZlz3KWYhlw6H5/B5TVrP4dCSCgVAs+PDwTF2WaXuZfF5CzTJY0Yg001Mzhd9kabVVzW1xlLUtvt3HPRnDApDkv
#YH+S/mc2o2Va3AiWg1mYYXs7ip93KqMghZo2kyaHZsiz+atyoBZVafIAnoNaDv/RUNBTkvEpRg5YUENCOCnv1SIH/xq2TdZJDyJ+RGRyPPWFBuavmjpPmvWeutjwTMh/6sbv5ABnmSyPUHXD5+tLrrygifMOiI/LPIfEZTPwzqAt8P/4z2EDMgn4dZlhnBoJFU7eBBTaMongmMRfc57NZS3xrWhg1mp/N3AuZBsPfYdgZIvGmpx6rBp4LqsS8++oC2gz4hiQyZ4ObyYn1xeQFA7bsNsNvHOdW28H2UFd/3auV3en19C/orxdDsOzFwlyN8s+grnDHcKAm3J+p3DrqdjM7I2l
#VLa7MrriYG39wNKMghMOeg9sPcnoUiw41nG+lmF7YJGy3qMwkywHjg1GXGD+crX4Fgo/+7/C2uWaCYg5+p7A5uO1QuEsFngJUK+qnYy7Llyj1q0yrNcidbDapsrrB4Rus2g5THQmBiZGd6pox82pkbbBzhm+A35uIeZj2K4+bKvgurCsi2jDs0PNrpi2qvJxhQq67gStXgNn432HhcJSTJu4UFWimF59eAul1OX2N5GHfxkn1S1Tmp28sRb1hJ3T6m7Pr5xtknSlRwXNo9wOcdDut53AE53WtaTBgV6rs25vCdYxzQDJh3b4SxmLHVoPj42EyJHa5Q5dvIvOaG8r8EoFoL1P
#WQsBCxJ4l0xe4FT8HlRbYnYwmPhXAbWrgWHTQPBxvkLXsBtt/OqTzv08hxjNaZKJYlTNe5WZXVeAXdcjTcOrA9pu/Ev7gp+WtRnsxzQ7Rp7C+874xRU2xD/vdf/XklttsRGbsl7r/F0y5FnoVPDS0TBM3CXh5YSyfpVfV7GRMqWrpZ7aUwrFbLOX8d/w5FvElrKkO2dC0DnrTC6lAzHPW+aF7y1fcygaFPWQfR1in2wtOpNGHJJeJYcEf3BAuk/6w32/Pmd1r/xYB32L5oZd/gS2I1UBsIGBUnX74a6x8A7v20nzOUTuZKl1iw7lap1dwOtmy61/Z333yVpVXek1Lz/0EzPS
#ub5qDrYP7SV2dcXdMtw8q48+XnePPl63XpC3TXAe23ZAdcvTCHlmyJYJTWP8VmmfM++6UaB0sVwXectJHQQeTvkoz+l64HhF84L/qB6wlCdp79nUaNNcLWxLR+ANZtW/b7ZBXm61jWT7TPgtayU1ZiLKk3vVTm7rteEv3e428ioZB7LHDaDImXSJXY08QbElVOxkkTwxslqwDCb8WSYQf0zHXn6b8YZE077CTlvKZgWq1t26FztSbT2iqi1FxY6N8yHYyAVrdyphMhv4WaYg0vQU46aZY9UJvIGlAU2wWLqTcCRHLHnS2zMDMYt0XZEzWGvd0O1E3jOMlRa3FRK8wLcbEHUj
#W+9PSM5Bc8VXx5ynjGaQjJewazM4yWq/vI4l4WBOvkqE7ZYmAqJfFsHZ2/W9huvqbZCs2hDZu6NEl4m6HQZOyeSO96Rp0kmcdq2NwUBAKcP1ijKKIDrOyjRd+500fYzqaZF0+je00GzH751elQ8nz2DzFKZoucSVfYMTFSUFPokwqKutjhMBWeQattjuq72vvsVzuSzuUx493PU2uJDu56E5kSJmsqp4DJuPUgKeURvvf9SnIwDcn5IYm7QpncvdxbuoqildAa8ulvccFIDednnDwK3lZ3C8szhdm3iB0fpUf+kLqCom/burx1Gt/8R0vrub3uDFmpZJXKIwQxlykQfgcwmk
#dwCEaoXj1IUkOIeGUB3mQh03X10Z+8bsRLvrBVd/4HEfL2g2Z0LlRo0WXU/5x6H0WowuWYHVDAgb7H9d0OJstj9sZoC/cKCB/Vs14K46JM13uYBHaju1LxMkNs/x1RsoymHEeE0zh8E7ciFiroLUqW6krhbGjnA83JzVqjVVW2DYqmUNVRwSHtXhWya9ra0YyrfJIj7PZJhx2Bm4q8DOA4xsAet3hrm/Md1WOtXhl5XNCybU8l13/TcdVtl4r8yTSb7R+bdzjtVbTJjcAUJQAXwGplqQjx+cCsBm3/biup2aNpjab2yVpCisP5poimrPDIs2Y1XY37UKsPiOHTnXOkvpt5Ub
#PZnePAG4R+SHrlW/tIF+KWUkBolAKG/vIZKoXq+CthqwE5hViD5UQMVJLPlPy1JRabMHixqg2xztGcVyrK1gdo3FRg4xy1YWV+njlkbZhopcrn7f7shBSMV1J+fXCZ29/urlnBf2dqpWIrR2M1oOritEtSxcqfU98+5onMux2v2MbVW40hxYW8kPE/w1Apk3WBCrhp5vbFXVEvzS5LKStyxE+l20qpr58HYEmne/+KnnaR2Nm1Y0fEfDT9vtTGM57983nisw9TEl++pSxgn6pF/DMJSvXvYlm7bd1ex3GPlce93Bg7kR4KTp2gR1eQPVuL4Y1036S0ic1f1VZcPd4WHGVoOW
#iJhkiVjAumTy7atWN0DkAdIH8AMovRlSrOD6LeyYQXaRinB/2G1b+JkW1DYr9caeOlr6d4oq7DctxO3JbL93cV0fMvq8UK7fGffBr23e5CWPnW+XSBauj+18PcRPRKqcSucapkZWUkxp7Jw22Ev+AP4H+4Kv12MmLYX8ghW06SXUrJnIBPAYY2edDoNRPi8foZbWvZRerVJus7cqquIOBKu5r0v0fqib6Jr0WnN2MOV57/9QSwMEFAAAAAgAAACcXewSbwJ/CgAAei8AAC8AAABTY3JpcHRzL0ZlYXR1cmVzL1NldC1TdG9yZVNlYXJjaFN1Z2dlc3Rpb25zLnBzMe1abW/b
#OBL+7l9BuAZsb2NhF/dlkW331pe43dzlxbDTzRV1bkHLdMyNTOpEOq7R63+/GZKSKEtK7CTtXYHtAkEiicOZ4cwzzwz31YsGgX/B+P35xXB8MjZ/HXNFpxFT5IyHiVRyrslYy4QRxWgSLoha3dwwpbkUinBB9ALeaJposmRiReYyITSKyEqxhMSJnHMQFTTsPseD8dHoZHh5cnFuHpxollANW8k7+JrBjw1hHzkIFzcFCYSKmdnpmM3pKtKFlwdG1oyJDS7Drwa/DUbvL84H5CaRq5i8WUXRkRQ6kRGhYciUIloSRsEYlNNWzkAax1YU1XRKFSNm647Cl8Fs2g3I5YIr2BY0
#FVqRKy5mcq3IPJFLohZyjfv7vjLS7veXc2pMBUu9NPhn/2x4OvAPwwgdm0/Hubg3MulH0TswQbmlF+8uh+8u7TmON0qzZfA3KSNGRUBaOlkxsl4wYQ6of3RKwgUVIAxUBK+w2U9EgnbJmoPprTmNFEOLEzTRLPMPID2YkAohNZmCs+RKzILGi58b85UIUUEyZrpXrbqza+aZQD4ZtVtGGTii11Zja9kL8pbBplQv8Oiy4/KOyos7ZQXhr0NYMdYJHsxrFNHDrY55wkIQsSE9/OacLhlpftckPbTI/tWP42MQPTmVIY0mQxreUlC9mQtWRofjKW6gnOyjBY9mENNL0sPHJQ16
#gyQBe51vYC+how0GJheenRL8DGF7s8jtMeE/sy5zwVNORrMe3GDiutNSuX4YdmWlu87h+I/PSaeH59h5+MiIfQ8eUsep9wvbBZhvxo0vSXOSoUjg0sWs/v3HNbvdTP8y+3E6XTPr5rEGLJik2dbsdn0Nt0PDhGf29nPD/nQ+7EdKPugvEzIY0rMKTGk8i1fepsv8x+giCHsMRGLC0UacS6wts6tNdoYmTK8SkX3TgMeNV0+FdJNIREG8gu/QJXXgfcwEB5E7460BvpiFfM7BXbsi7sncLDTPZxL2w/MwNYJ0WHATEEilwaBPlEE7mwQAViA7BwnfPIrPpgpSj0w36dF3DwjX
#JITU0c6iLAYw8zhgfQwLYc0sg445T0AHsMuVg2I1gK9QGmY9SI5AbubHYX/UPxtcDkakFBrmg0vcHjyYoR3q4+pU6hij3971oipGmy0m7g5PL476p/3h8Lh/2c/Q7vGpu181MjmY6oNlCWpsAionPNQQKTIxLuZsXVmh9iw4LrfgOOmSdLI8+zDEBwyOqXMGR07xiLvX+WtlEPy6VX1k3UZeGEw2vyYfEnbDPl4fHp5RHS465YUHpN3566GpfJNJt/PhX5PJ9csuPJpMXPHptrvBW0wo9eGH6+A3Gq22YCnbDxCjsHn71UrcCrkWP7dTrMBFLRUmPNaHxlYVYIpSLtQ/2KbT
#vFpQfTJvFsDnKuGa9X6VEOfND/aD6zTCdoUSA6q5bpBz6dFibuTo0PpU8tBnqMgAlAxBRcyOZATijjZUZPql+GdogoeLaOsl7NIbWjBHxB0xm7qI1LY4l/Yrm35FE4FqNse3PI5ZWoPx0V7mf0rt/3xowMQumctoBm9NtGfKgYMo+SONZ5CgNsupjHhIYNvbZsn2UlHQgE25HS8sZc3gU7RT9OQWNzvnshopu0EFO7BeRff1TjmS96jOl9u124+ld8JEEJz6HHCljs0VI+eA+IAKsV0LvWXgDYKKSHrPokiuG1sEw7IYIIiQReM44qm1NWbiC6wLBSkPuyvfpuQn/NdXYHQh
#es+lLgdwLqUk4Zytez4R9ewyzy83MVD5nAaDc0K2xU+1jMl/yMVK986hGhW2+Fx02476VmNnncoVvs40f4PhvI/SnsKtfhhCFOgxnyFMu7o0ZuEKInQTDAHnQx7TKHt0Ap2lRtKSAJoLtu60x70f4L/v211Ir3bKfdqW/Pj7RK4vwN8eyJeyGb4gVqVp32Cn41kBusR+YZ+PVhFz+noWQ9HxyFkb/gQWt2l3C1rDFjoXgssBGiuc+uRjH+/qG/joYvoHSLVeffDIbTsQYuWtx/Q3lCMfABhJK5IhHwg9Jl1yNGqXdWofklan9Xsw+BiyGPUIzsBfwJq6O0C0j4UZL3lUPW0W
#+gBTBz/X9AAj1mPi2xzsRMysqxzY1LYOcLA3DMkiWXPk0QuWjYnMOUPocO0mOhgAsEwV2sG0qEzZgt5xmZRaiwq3gULwsOy9Kqo+EF9gsmNdnfkEbDPuszTa9j0HxPW9dvpD3ESrjl9/qQmQNf/PAdDuA6AkzeD/2QjIndm3MgHKHfYso577rP/6k55nAPk9Rj2IIapuhFPE4AOItTBazUrDeIReI86fDyEUQxpAKjpArh/4HMCv0DGa5AHQ0vSWia8yVLkPqb+FmcozVIH9QP3PIcsThyxZHj9tzCKTb3HIksL2//WY5akzEf/YK4AUJRs6VTkKgbcLA6+SwCeyrO72YRWH
#Qk9u3F4YPE34zQK8TGdLLgCeE8xnRYAsM8RyA+LW9RQnLfDA4JCKwXBXjIGKJ9BiZp8b/M03GbEl9A9uKmC7/bVcReATaN0OgHGGdIXwprOLTJRCNcDIdGW6D6+WmHl9Lj1tp08uTOsMGGKLXAWIdCsPLUvRJ7VuNYeGP/doX9FNlV0qFAO0HYNk72xKFQ0e1+nWUxT81t2ybFfkurbOMpUbfgel7T6iMmJKRncuEHzB25YXtvCaRkcUjbCc6eCWwrjiCosr0JD0ia2b8o7PbHHFve6wiOALtoz1xjax4JkIWklgAalG4SoxN0qOhERY8jO1rO53nJISlQgcnyk2ZWkz5iK+
#qHq5RdsmTSk5zbgSNBjQPXuGD6nCLsTaRGylRoPlkms3Q0HPZ0zbN6+KU+1DmP/O5vPmE2WkpLtAZB4U4PEYj8akPKXgtW5eF9IPDg9PFM6kLpKrBeTuOKYh4Eu6qlAOXAZ9GeboFQK3T+e+TjjT8OF++PFKkR42ueuTuSs/b0yxswjSrQUPrLUm6s1gp34Mg9O7dLC2c5dztGDhbS69mEeFJgGKnEmGXVsbSOsIhAQZ+FmmzudbddCScEPPLdc17vDYeCdvrbLUt3mfeFfTxbap+1V6JMOC9v9fJJpHhxNLzzHJJ88dZYVs30XF6oR/jr7lqYRxxwu/Ft3n2uEeulG7X8vM
#GKVgz3GD0tgaWdHs3gEnVr/gg8jddBSnJVzhzYWfbq+Jt7p4O2IujXrs3w9dopQWGVoI2dmDYy8Mojq+qt7ly8hy4t4UB3Y7X9nYVbCZZ0+X9AQj3+fkM+9IS7Zjaxq6MWLhrourgTus8sSsGDcVn3sG2hPUmxGbMyjrIQsuEyoUXq929guArjkHP4a2RnheLPqmmNY61297MFji0LnArRGadcKzF5hdb0agw44Apt0sLUXV2AyRU0GVNyVq+6rEiCtcl+BbQcBD6GrcgWp3IYAnaqnh0tSu3eZyNWVLimiD59E/PXWKx0gO7TAJSmhQ4PmuhvHlEhpMiBe7lkJSbZcWbotW
#6tdHVhn/6mRP9K+4i4jddP+Xjj9++oYuFYrwuteNgDP+5esvM9wv1JRsq0dx+i0r49S8uP6S45F8xYgsXUuUa2Ut/Lg72v8CUEsDBBQAAAAIAAAAnF2VCwV6bAYAAKAWAAAtAAAAU2NyaXB0cy9GZWF0dXJlcy9UZWxlbWV0cnktU2NoZWR1bGVkVGFza3MucHMxxVhtb+I4EP7OrxhRJEAi/IDt3ald2t2rru1Wpb3ealud3GAgIsRZ2ylFPf77zYzzQkhoYbe6yweIE3vmmcczj+0cwHlgLKgxzCK1iOAuiEZqYcDKUM6l1UtPy1BYOQLjT+UoCfHOCjMzjV8OGoBXf/j1
#8svV8GzIrWtpEx3h8KmE8McM9xvO7snpcHB9dnVz9uWyZFpEILQWSzI9FWZqxWMoTQ+k8KewCOwUBFwJ+otGcCnmEmZy2QMtYy2NjGwQTdjehluELCz4Kgylj7A1DVDaFnhhJKwAlUeS4Tz96/ji6vyUG5+l9W6yAcPMwQ3zdfBbY5xEvg3QxCv94IUtaY4WjjrcouvoxYX1KzTvLwJfK6PG9j4Fc38cx2HgC7Z++hxLHcjIl/fNQ0cBDsrHwEDNY+z5GISBXQKO1CIwUjdh1fvvvNG4d/V4pdVEi/kJztJtjHP1zgENrdA2ibEjTdMepgeJsWruAk7twtk81uoJpz+ykOJe
#9zVQkVFhgEGofYL4AU+35nEgg30m4iQws5NATCJlbODXTrmX9vXKfWlmBq6+9grrOLHKn8425vp5iSbYQrexatSrEfpncaBylpG7JWVyilRU9qYUkHK48sehESkZ/iCl/HqbPp0rhUOTGEQYViwqnIse+Y7An4poQpiicMloChxrQiSfST0RCNsWWkKkLAQRj9DyeyINa6fFRIeltH045uFu9FgEoYGRQjc0DNMi5oEKf7Tpww3JM+JNYmce46XXGTSdoMa60B+FP5tolUTkS8Y9MAp8gdGESMqEBBg9gByPWTUp4wLLTw3Vixz12cEwiR2b3h3COxuDVYBy/BTIRe6UpFsl
#GDOW4pJsI6J5RvaX25ur2xs3q8MlIpn3PyoVShH1oTUWoZGwIHJtHhjNuUiNMx9y1KNneTcKcoFARailGC2zqOTo0NG0QJWCltWJ7Je0e7hVu4c8GU6/Y4GVVoj3tytqSxSlzgWyTYW97D4Ur/8UXO4SjXfaadq2e9A+5axtr3c1ViM7D61jhpNWAP8FY+i0jK+D2H4YcDTXWaJ04SVbUlK6Vm5My+Xcr7jSvLIodV1fwS7TIkwB9G/UuVpIfRY9CR2IyHZq0HD0po+6ZkUQmT/kstN0mdDsdlPG6Borzct4h2FRujt8633outOBld7vKCvQ/OYMPWSAIIcOhP0DtJy1PklM
#N2tQEN0meJ/Qo8tvlCZMj8FSRLmrVX6XcUfp0HCv+I+qtoDWwh1GElqiE+lQM+ldquhjqPwZ5bM3ZDK4vRGPyxYXay/jOeWxxvjRy6r0qowiu1D6sea8C0VkwMYuwzvVWumMMdSHRmX8Qb5nmygWTqRpMmV5y0QN5JNE367ievgK1YELbByEmOsU9eMSo0NtR24j5LxX4wYHscqmdTt2Vu2URUDMWMTwLRayJnmLuCe9JLEFg3cYn5PmTeMtFsg6zugq0m3MChe4nVmJqipTm8m44etbs5Xa69P4LOuKJy71HqiE3EPWjYrJMtxyC3cqCLsKY9f6ySGnOcWYtxXJA7MHhDIh
#JttMSPsQ+J/C+Lt/+uzLmOXgQhojJhKqbFefZFWVotgIuNTcJ7LWOAnDbKvwSmCVgSRZHi2Y6VSWBCu32n2TzbxrhbpLZT/RnLdr2KDLV3RASd7KhgxsJ8u5NY+e/A7ZEjJqd7ndSSWl9LL9M4HcRm5p/ZFIKo/q9SsLsh77lgF0pX026zirRigSwj3kVCkSo1rx8A98Sax3iWTUOq1nQNIyux2lW9r/b5A7TPVg+0RXn2xTph19vYu0lFvbRGYF3rGeJHQy4k8gR8X6e5yuv4WxzbD226jcCR3RetX8xPtQ2v2u76V237CARy9rOFkTs+qmhTd867uWlkl8HwcSwfmOZpeQ
#9lbWlHXszpWczgHtRuuSYU0aDB4HGIzr1ncpsklvkZuAJtd3ha0XN4mrUZXezGFzI1PWRa1srWxijYagOD+0XoopXY1qtpYnQs8+04erDa/FmrCrV1qieOuwhxdXWXxf9rJjTubOOQXTWWGjddvor3iSUovDUqZl5451WCM5FpQf67DyarllhSRkIzo5zekUjrtLOpzBVm7oSFeein7zdRyr9dLIaibt//anhcq3A2OUH/CHTf4YWfnuWT5NZmvVTl8D3zp6eulykK+SW+FfSy/7IPKTAaTL2PviT4+9CP9fUEsDBBQAAAAIAAAAnF2OlC/6NwcAAHMZAAAtAAAAU2NyaXB0
#cy9GZWF0dXJlcy9XaW5kb3dzLU9wdGlvbmFsRmVhdHVyZXMucHMx7Vhbb9s2FH7vrzhwjdkCImNZHwakzdDUTdagTW3E7oIhCQpaomM2MumSVFyjy3/fOSQlS7ZcpCuwDVv9kOhCnst3Lt+hnj1+BPjrjX5/OxiOTkfu7liyScYNMLgQMlVLA2phhZIsgylnNtccmExhIRa4SFh8ndtFbsEqsDMOiZJGZbz3yIsevBsP34295NHKWD7vvVD4nsketK3OOSxnXAInpULegMmThPMUpWoQBhaa3wm+5OlTUChdL4Xh0J6yzKCGx788muYyIeOC1XEw+SQY+tnpXTDN5tB11/S7
#NFajrut2WPaWzbl7GXmjxRS6bZNosbAHQ9pren0lLRPSvOarbutixuzptBVFQT79LrSwPH6ljIXWpV9wHYwqcQzwHUBVcQviE6X5jVa5TPsqQ7/7KyZLwZrjSumxcg/vvZFWryrq25qbPLNwCKfyTt3y+K2SLzKV3BKm8cj54u4re0poum2JhkS1F3XxpZoQ68MNvAchQwrc44HEaOL/iqPgtEB8lGWA5p1zY5m2EB9rrfSRj+LIqsWW0oDA5XDUz41V88HkA0/s9fNt81ySUQIZgyauIdv8DQovXKS9TxjM8hr+oCXxyKVJ1BtrMe9GcA8c0w6XtWWOPtw3inbekHJas7Wi
#vqd+lzCbzBow/8vuuyr5sv/NVtb8eN87/pRwF9/eGUpmN9syd7l1j9HWN/mcS/tGYGVsFZxfuum5r6ULpiVlb+uEiYyn1F94Yz1Bpyq3g+XVbbI6am3V1Bqh+3Xlx1LZsp5iBKH6oBfwrZZ+O+XYGzJT5FOxlbpksc3BSSnWcubVnrbWmdXpVND7NhgKqx7odWHSoCyGSkervwwm1hoTSnrWRCYvhfkH2CR1Wr+FToLd/zI+CVb9JwllA/GvYZTvZLJ1951Mim07u2jaXEz/OzZ5GA5/O52UrXiMtb2jK/ghNN3Vll2v5Zbr7hmix6zSq+j6wV17ox8WsBzCr3yXPTu6VPWm
#uUM1p+5OhMOLbmFUb2SZRdn8I3QCJp1oJyef84XSyLRIlcSBwBlqVVMw/I5r5OVdRG2IQf3skRaE/PJ41D8/HY5PB2/dg3cGlxFxG3JW55hXzDwghAegZLaCl6ejs45ZOwGGHPPgIJ1Zs+emBQZTn74fc45R8q9IEdVW3cJjco7EhrVqwWUYNJYSXdZ3InGDApYhhaTLJti24cfez2CiPTB+DHFmoAYM8VRoY0MUWApLYRE86crnyU/vNxPCK+0iEyPQ+4DVhS2AZWtMox6Mkd0hyRg22pnzwWczl6kzzKk+IJ+LeWnJhKVXDE2YKOWGpamQwszW5+iu8zkAOfSyOlGw28ef
#ldEkHzGLqN/PCl9dPPgn6rTLGYKNKM8X6Ki0FdTI3sKKqtUOuIuzU8qY3KACJ83NZpILl3UE67nbGKxDx/3TIUtuscOa4vktXznZzhjMgAmObjDhiKSfHdnUBnmk0SHegyO5KgGjxwmTlBxMmiUuxr17NBJSxnvhxVpnYwksjYyFR3hNsoWDC4erm5BXkxXQGNIDqu90nWvCJ4yXzlAnM95ORp87kMc0c1F0NpT6sQ7JE+X7iJgjECGTRzThxOMlZ7eu3IdaTajEJBUcGlc0TKyfiUpXIMiPKabYzC1asIS7sAgLc+R+irN33fBsGid+IKVKTCg/XcAmuchsjIKSeZpxwl6S
#tX52pozf33/JJ5nC/C20m6IzDI/Oj86Ox8fnUGl/xr0bk4ObpwDC0FAmZ0rdQr74wsiPQ23Gg7ZXzMwsJXHPl7rmiD2uSmuCYc4WC093mx+dqFNUJ//d3T00pZGvj2/hnMvrGuuYKu20Q/0dwvPP98WjouDwuIAvOq9evzk7uBoNTsYXR+fHV2ci0cqoqb0Khl/1c62xUn/jmpraVb8s3ReMqnFUyOt4+ajP1mvxsEJDXde+hwyrLn6DJI4c4W5aNbuuagJakRt2Hrh1o+JbUeMU1f2hwdLaoWn7jNGeYgZzmj27NcRxKMdDEmVM7EdgGqbozWGH5j2IsUlmWDHQ6rT28E+n
#FXVwskKvPiishw4MzqFT00TtiBKwJGUqwOddSqe+mJ9KDKtEeXGfGr0bBZoZIz7xFheWbw0MNY+L32NwGrLMZecBUk3I1j34qTha4fUTOJoYzIOn2AhX2DWo/dCsiO0j41NHJNS/etvnNFERj2heCmmvy/GjqntrqxsHa9upo+yjYWhPky+VKrgsh7RCFSF37cJZF4mjz360JWrnWaK8ajoo1Utwvae8fAxHFRLEkYJaOYbHEpN7JsYqS3MyvU5M2IhWyJp33OPNCnqpiHbK3Y5tovYDiab2TQtck0Z8pSoIa8ITSq1ieJhzJh17ryNK4WgsJDqLVh0PIAW31+nt+ilGsFZP
#1Tj6zx1OUu07h/8oQHqIbITENlzBtKF2Qw64fS7m3a8evWXjzB01D8xflR1rszbOxjXYihHe78GR/E9QSwMEFAAAAAgAAACcXbCbHFFLAgAA3gQAACcAAABTY3JpcHRzL0ZpbGVJTy9HZXQtVmFsaWRhdGVkQXBwTGlzdC5wczFtVH9v2jAQ/T+f4lSQgG3JJ1inIUo39qMgQldVFZpMcoDbxI5sA0It3313DoSkw1IS7Lt7997dmc+tAGhF8ePdeBKPYr/jNUW3McqCWyOMbiwsjc5BQCatA70EURRsEw769Ct6tlqB3RSFNs5GQYl5M4wH09FkNhrfVbB9xaGwk24NFrdo
#RObhE6FggXSUYeIwhcUehNpzJiKQf6JNCtKC8azI7gFElp08oipDvNY7S0xztFasEJbaAIpkTWlKwgSjtDuxJSzGzlBs0YIkcRt3EjDpT/u/h7Ph1Mv9RdKrLDMqCwth7k7DVmQyFQ4jiAuREBBjCuvQSPtCO6M3fKCYhDAIcqW0wfSUaHw/m9zPzsWP9xSaR7EzUq2e5hEMWcCZMaFolWAUtL4Ey41KnKTyf0MX/jnySKkrzBdePWYhjMihW+G3G3p6JYt2hc8thWv4+nrwBqqgL2C34QGS1OS8DWl3g07IzN7SlPygWegdEzfDZcpBDZSInlFK7u/SP5HznDhccIaSVflu
#b2uKvSQm3j1KasGpIFAYvZUpd/vkJ1ZCKvryhNeGgcw+9raiLUqxVdHq4rzx2n+imZE5Za6byg42HDofOkd2vOQSuiGPY1N+NNDKMb2fuO+egXr11LwejHQYftck42qKuaZqHG8ndM5hncszv5N0f/jSvciiwPQKQta88rM60Bndm0fMMr1rZEyImFQbrA4PZzEXmvGRu/G+tRWxObzBwxoNhuPFM118HoP/Mbg+ybEe0P4Lh15QS1z+JVyICw7BP1BLAwQUAAAACAAAAJxdrTEXQS0JAACjHQAALAAAAFNjcmlwdHMvRmlsZUlPL0ltcG9ydC1BcHBEZXRhaWxzRnJvbUpz
#b24ucHMx7Vlbbxu7EX73ryBsAZZRrXAei/SoiOJLo9axDUtuUBjGAbVLSYxX5Jbk2lZT//fOkNwlqZXkFkXfug9JVksOZ7755sb8enJE4BlO/3ZzezedTO0bPvfM1EpoYlaMcKENLUtWkHFVvZGK5s90yYiga6YHJKf5Cj4tpLKL81opJgzRTGsuxfDIHXBxOT2/n9zNJrc37Rl/YiZDiXdeINdEl/KVMCHr5QqkUQPSy5KLJeGGSEHYC1MbQqtKZ4bOiWILxfQKNrYyhTQ8Z3ResiGZrUDiipUVU+SZscpZAzvq0oBRhBKdK16ZTOeyAhOsJURLWFIxaljRSvUHMU36Ri6X
#ViOUdSxFuQn4HJMFLw1TZ7Ch1gw0ZmBMvWaKmoAFPjNEyh63kmWhURWQWSbLW0grJXNAk5R8wQxfg2XncFzkKg1ATholENEbcM25FW8kiskZnOCwig4Y2BPYG11XcDJdgOatUDwXTFBgyVq+gOFUIO7wV0FeqTAOy5Jrg0cAPiXLAVQT2Tgmoi5Lb+aaUWBTbN2KavQW0XWeM1YA/htm/oDnsHVlNvh9ZdCRsXupW671AkRv/EouXoBxUm2GFleqNyInpaSFVT/w+FWqZ6ZOtVMpmCodcRE95WBI3cAFt76Xi4Vd+TCBvxSjRUPu24fZ3cMsBM90ow1bD89liaiADD382ljj
#dAwhlUQT6A5M3ehhE3+B1wglKkN5WSvLUlRFsDcXI2io4kwPj07+eLSohT3WRliHGFNmyE8r+PF8XZTMfOGiAPb1z57srxVVdE36Z844viD9nj09Azb3XMR82s22My/XhQwa8MEGu/rdHdQTXrcR+fzz3f5kINiDRCArg02gDo+EYSB/7m+nkuxSKanGDoWpkdVZrFtrVyxoiFqRDFLGowYoxfKJZMj27qJtUbH2j93lT2BRz6iaJZvej9J/uT9zasDCIP674oZl36kSmHKOH4QNCGBsQ9B92Vl/Ir1+77fh5VvOKpt8vkHUwIez446L0LuxJ07IXT2H0F4Rm94oySVmCMPS
#5MFFXtZInN1R6fLs0Pn2IAsQHw/fUaKX/w3U+nVfnbrgOqeq0D6EbSnqVKkdSXhnQbrCTKlDYO0NHxtxiRfoknLABMLSJ9py04oNHpJNPi1sMgWuVTx/hre6SgP3YE7/+e9iin49BN415EiNmpQ8d7muYAYSjAYT5Bpx1MMf+jBm94x69FM5mDVt6tuSNSDS8pEiU1y5tNsjViJvNMIbgItkQ8uBYdkkdiHVmpb8Hx5SOf8BKVdjsmglFlxXJd3YbZr5lNzYdDe+H3+7nF3ek1sgewtm4ERQMVYtVghRA6GgAZQF27pYBvrqrWtcGkl8hZBhpjHO4YWFtKtRq801fI7qaqVY
#Bq2AJfs+aVi94euKCY+y7aJiQPWuA8FntDxfMWTlFTjuz+CyUNcYGG9zsEPfyYGCOtF+C3mhZc2cyzksnlq4WfFlc8EWFPsu4LUBVT4ond+ogOBdQ1kfjmsj1y5076bntYa3W+vkx6cASYfCLRFyKeDdpk/Pg0EgQUMlCElakoIamobhZF1JZSvLhQuMBhIfg75Utno86lcObnnqJVwahO/Sa/7US3zbROugK+mAS3yF7qEvsWpCycb3tGr2MOjOAQRsykc2pTVv2R01qzaPYISiLkB4Zj9k9/QVCqnIpU3yD7Or35N/EtgMTbhBRbJWk0PFy1ZicnwF8GGEYLNIi5APoE79
#1i1JaFLSHMRV9ca2SqOocNlinmAe1+idm/fl9vjU0HGAPhfADmw2YkCHaEZ81An5CoyCEg0fJgW2c1QpSD39XNZlQeas6fMBkjWEA8fOe3Khz4KyFHeO7S70adI0BIUUfXVH2Pan0W9of+v0Oi1E7S5oc7D3bjod2GADhQsI3vfO3l5Ism47YN+IGs4UX/fPdp+3tW94zcQSmbU05Bc8syM4PTu8BflWbsAImuwaqcz+7iRGVqRb9rLDMUS339C4BS0124M8bWCPtNgLeGicuxzsdpf29+G5y1j6L2zjT9vp0F16d7rM5pmD9s+dLxFGzXOC44kgOaYbP3x2ak0ZV6PE3DSp
#WQP7M6ZtBp2I73a7/2RR9GBm6b5UzP/O+ANQoDUZRkh8yJ4oibaekAcY+xdcgRWO0DhhA5vKObSjzY3JD4mXD0AM/OiLUoj/CuKJqk0baIFlj788baWJC9/ZJMtIZg84HZDTsHwBwyEkpo0dclz2mykYyX3HkAHZto7OrjiDlHV6Fe08JdnUVU5yiqkvOsDb4eUfpwf2E3WjEQTgbTqHUUOhXfXOJosmyXWbinfCIGBxjY3c2CWuOv5uRB7T7uHpc8qqHXh3v2/jfbHlPHyuUqQTIJKFFwliMYDJskmEUIArlcRcDUe//Ee+jTbudy0+XchHB/yRbL1nMD5CJ1dQr1+7L/3S
#mYeTWdA2BIdmmfsaGvH9/Zq97sMgXEKHjj0fLIcRkZEXTqHtfZHPLLuR4ksp8+eoPd018eD9TbudixW01tBnCsYhXUI8S5NpWcMgCcHv+0g7pWxdNr5QxXGY1zg0RtduMBMGEe1g5a+zBrap9mnY3Wy6FtZexlGxrHHk9VdfUEJ4wZLZyqkwRyPdvopqDaf0rqm90XTTC/Rocxx24BtfCte0NV2iX8gU+/8AtWOAQngSolhfFME3bgCAPBfheYZ4rOkzePoFSOvuPFvntVzbGk0cZ7tUH9vrz33ziev3eteWIlOrg232R8HD8AkTgBcb1gy6Yr5aCu4Ug2V/q+ofFHXtEcLx
#Y6dAF9u7l+2Qhya0o8xo75TzX81mh6c8Z1OMbEOOZnCT8f6/2skZ6tRcynJLdnMvd9neN/lbdW7DF5JbuN8e4L8FqfwVHiaM9oK8Wenuuv3dnP8PkdGONAg1wapu36M2zPKq3ysjFg1IbxWxAV7LjqsGLo8n+EcdMP4+2EJl4HKT2/nmbplDbd83uo66B3U2Nc5JQnaYWhH/3jUn+RpB0Tlq/xVda9R2w4Kj3/5qliXs+JRC1mmnE4ADeh83RLoBMm1I9lrz8V0/Pr6+k2ysljVe8Tgtt1MSuHw7vXgy7Ih/ksT7YGuE2CaVDbXArMNqhwsGFyjJzcKHDva34B9A0nQ5fvU4
#3H68H/0LUEsDBBQAAAAIAAAAnF0CPp22TQEAAFMCAAAsAAAAU2NyaXB0cy9GaWxlSU8vSW1wb3J0LUFwcFByZXNldHNGcm9tSnNvbi5wczFtUV1rwjAUfe+vuKgPFpY+D5nD4exwDC12ImMMiW1cI20SkltFNv/7ktT5Ad6HJLcn55yc24d2ALai9GMyTdJx6jtXM4a1FgaUZoYhCFoxA1TkQJUqeUaRSwHjZwNrLSt4UspEGyPFHUhtrwGrFO6Bak33sCuYgFrQLeUlXZUsCtqPwboWWaNRKamRWIXEW5nYCr5aKfjxj0G9P55cdZzJUApkAqEPLwzJf0cSigV0TKa5wp57
#0Rs3GPOSeYDM6A7ISGQy5+Ib5u/xPfyCJW+ZRudJnKk3OvjVZsyKC+uF5sjIgmrh+K3YpmE5oATNaH6eQA86y9aJpP0YYdANj8p+42voEiHxKk50zB9eeN6mn77eottQsdQjmhVkutqwDC/kPpN0WBuUVYN8Dc6Qq4n9yXbr2wSRO1+BNuA4Nxa0tsuo6cLTjWZkhzA4BH9QSwMEFAAAAAgAAACcXY09E0nCAgAA+QUAACYAAABTY3JpcHRzL0ZpbGVJTy9JbXBvcnQtQXBwc0Zyb21GaWxlLnBzMXVU72/TMBD93r/itO1DK0iAbwgYovQHdIO1alpNaJqQmzitp8SO7Ctb
#xPa/c+ekbbKyfNhqn/3eu3t3/nTaAfrC6NfVdBZNIr/iby5xa7UDAZlyCCYFURQwGTpIrckBNxJcIWOVKpnARTS9glRlMuxUcMNRNJhPZovJ9KqBKBLC09AvChfeOaP9FdpJwNZsDEvhCR1MjQX5R9oSpEb6e7+RVu7BIpnJGGXytRzKVGwzBOXgDO1WhjAS8carrS7mooRExpmwxAVO6XVWk+zRiIp0CWvpKGVaKfgIK4Mb1pGTbLq8IaUZZYtWaFfQjsas3GU868/7P0eL0ZyZ3ZgSmwnc7Bl4AWhIwL5WoLTPd2B0qtZvGlUhRoE74OlyMVsuDsZEpUOZhxFayuTmNoR+
#Q3nlETgfdK/rxGReYFkfUimT7tG8kMRIB9ogyAfvtYXYaBRK8y64utTBqgySuticY9g5/dxJtzpGRaIneWEsBpzFmBqECwB/PQ1VSuTQ3VOeHRWoV6XqAz9YwTl86dabpLcbsLbuQjoMfB1bCL1ezcNf1UcHJB94qpC4Fw4nz7jUVHokF4nvm8Rgt/oPCQRzcQ/BSMcmocrCcjF+D49sHXUocsLBBeHt0cfGSu7CLqMMBQo2u0kZcqGayvk7he++xaoGBOFqz7qx2WYJrOSue8mhnGxQBf2mkey1UJhykvT9zXNfv52IsMINaFRuPPItKYBn0SeQmSPvyIJ2pEeFfJmnuXrk
#/HkKg+nqjnqHSX6HC6vyLoFQ+JpnuRXMpF5zmdcIb5/zuKNZPz+IPnoIWnd99sf3A35zGorDgdmy8cz+3JR2Z75qZdo6eFBdN9zLDQn+XyyQWuTAdm0VymBkLdl7stRiRe7Sk0GdlPiBq15i//zy2H5ot+jJAUcoDMiBS1nOrHSO+vZB4cAkEt7VA/HU+QdQSwMEFAAAAAgAAACcXfWzOG6aAQAA9AMAACIAAABTY3JpcHRzL0ZpbGVJTy9JbXBvcnQtSnNvbkZpbGUucHMxjVNNS8QwEL33Vwy7PbTQ7FlEvciurIgu1g9E9hDa1I2kSUmmq6L+d5N0223tIuYQEibz3pt5
#k5NpAHbN0qfrm1W6TP3NrWVZKY0GKFymN9dQcMESUBVyJakQH7ClgucUmQFuX22ZNjaSAJU5aIa1lgZCWQsBSkJBuag1mwXTs6CoZeZAdgTk0ii5sODw6akrqmkJUSfj2aDm8mUdOgEriptkHGLvFcuQ5Q+NCDhtmPsv3zhmm3XY6neEPhr73W+8gIhIhRDdMYPEcQG54sg0Ff7SSYjjndhB2gC8/8KtR22ByFxrpWHiy3UphaplfrwHnnQ5392paWZTUbAP+Q31R48nfLWtPFcSmUTbgwuGpL0drgPILX0DMpeZym0j4f5ucQRfYJOsnbjQqvTudATdYQoPO/db410bjHWB
#F5zlg96M3CFuRPpaZ/+ISAa/gf5scRilleA7F3sFXzFaxJ3okpuS2sGAqMUesSSNSRBGh4TF8WSgYWTW0MuRqT3InreZ17Svbjg89i9ZnajcVzFs/zsPztGB6fkOfgBQSwMEFAAAAAgAAACcXRoewYRBEgAA9T0AACYAAABTY3JpcHRzL0ZpbGVJTy9JbXBvcnQtTGFuZ3VhZ2VGaWxlLnBzMcVb63fbNrL/nr8CR1ZXUlek7TT74Xqbbr1+pG5sx8eSm97r9WYhEZJYUwRLkJbdxP/7nRkAJPiQ7LTpWZ3TxiKBwWAev3kA+nbrBYOPP/rf83cXo5MRfcPPpcjyNFYsWwiW
#il/zMBUBi3g8z/lcsCnPeCTnLOZLofwXmsa7q/HF1bgkMXpQmVj6oywN47nPxi6lGoGt717M8niahTJmb0TmnZqFDvSwcxzFPhLllBhj3/d7B4tULkVvyHrHgsNDofBvmCLmMg31t/0kUb3Bi8cXL75dt9PTUGWq3NpMRoFIFZvKOONhDKwzcSfSh5L3H0fvzu0G7N4v9i/3z47GR5fMsq4ueLYoFsHNBzB7mkkg5dCur+uzQzHjeQQsZZJ11TQNk2yvQvQJeZ+88w/tSifxTGrJ8zseRnwSieaKDenv27F22WMjE62BhKd82b9WpNebboU39rqd54HmuTt1Ffp6ra5p8Eym
#gk8XrN/VnLIwZn2ccbAIo+AE9sq80zATKY9o6RonXiEF9omNZJp57ya/wAOGKwwGZjPE1TJUCvZiOEDGvu9XWf3E3i9EKiyJci5+vFhmrD8WKvP0yi5X/R9lGOvnZh/+cR5FSJZ1uh/8X5SMOwNGI8YPiWCngs8GBf3H8s9wBqKoseofyDzOmCd+ZTuwJbsEe6RZjxsN/1IoGd3B5rjj2DIQaHg8dizmQMazcL5diNdYzpDJlM14FCk24dNbnCZi72pUNSizile1pYopFRxdX+B3AcLrn/E44Ki8wU35um5yB8DtcP3rjRZJ06xZins+zcxoR19VQpVlX1iNrFG7Q7JU7YH2
#e5G61mcArUn90TBnlXORill4Dxz2K2OZp5IozFjP6w2ud7S0tsjnZ2EEDLGJiOSKrWQeBbAYD9jXoN6A/YNxxVbgSVOeBooeLXkG/ga6z+NURACkJeQX+62z4+lJveuv/3HTQxM0++mRLfTsLrbYDxLg7i3+D5c641Oes1wJNk55EKKp8IiBZ8dCiSGb5BmFnlmYqoz9tvC+ZhYEFBuFS9jxLBSBFpB+c6x3+1pzWZWQ4fHfQKj/A4+zTz+8/XT2bvCvCXHcg8fj98AqExEw9BH8srpJ7+uO8ahuQg/OiJ7Gr89GI89wWuXbO0pTme5rpxmFkYiz6AENJoxzgQgmIphvAQho
#oGB2S7U4jLVZl/PaR+xxLayqsc3BUnKwFR15t23Y3S5j7jYGXB0hAb5dZHEwIzW5RTcGIGSw3RkgDRCqAsfJMkHQLhUZZyCTLwMcGoS+CHTofT0bO/TKlWBI8ebjYy3mYWZURLy2GFkNYZbWNU28AZJGfj9CfAETAycAOBBrQhL93aGpJiAZ+7DmVcZD5f/Eo7wlJOow2P0AIUtHJQcMtKar5nZ9MTrIVSaXmsDN9+VuKs77ulV4+NFmaL68LmXg6xfFOGunjXH2RfFHMeUqfJPKPNkwxY4ouSmcoM5N8aIYS15iP+5YfPGM0K3dEAESgkx4J9wATm4ypMCMCWYlNLPVQsRF
#Tg+Ry03q0Qsp64yA+kZfJHtqd8S2EI0h69pkp28iOeFR+BtHuv4BJLogTUxTb/b2DvI0Bd6vTsxjAqrBF/HSVGchgck+Xq9LS7wK37Uossaly9W6Rvql99XRq75enbHNaxTuqF3NruZhQG1QioVFdBco3qcQo7z3PKXqo3MMOgcbMEovbaFXI9dbY1B+x4Ggz928TRGeFuzjmq03d0ZRlHWuYspc7b7Q4rUDlNYOG1e6NnpzdQL1XIyEpzbgrsJsIXUSsnQ26eJZnTPLlF+1mnY9FNL6xPaDwDsTywkqTf9LyeK5zCD9kIlIM8gZqF7oHYMOUP4gM0Jh1v+Soh64O7I7NXw+
#UUmUzYKD08NLlkA4h3RuqpHvgfV7MqZKXcIQNCaRTf2BSRGmVMKEGpfmgGZxoSVb6h4ejQ4uTy7GJ+/Oi0WPME7agT1VWTjNQfmQKYZQRstVDIxgUnkrHsDWJw+lEeisCNgTcU9nvw5IT4DZQnDoYvj3m3/2Bj7bL0lYQ+G0SK0ewh0dxfMoVAviaQgAHE7LtgCwyCMlQQQpZockkMNcJ+EBZJfpEpJxzIVXKSbO+NourGhl9s1fa8LG+CPLGMlZEM5mAnGVYeGYRzzdNjOobmiW/xf09sDq7s+o1J6YHcbZTZdyiAqIf14h5I/lqVyJ9CS+42kISX/f0FEgOEqxqvRc74SK
#oOeUMtpqTTqEny12AV6XzyGEGotH7e4xMnNS0w5pcBdMHlT4oJ8lUoUUrZcQ38Ikcmxti8kZjN7Z2aH/tLmZZXGqbUEtTduIfMYv+U2yXq0pQYhkugPgDLuD2nvHx4nrykuDAS20vmK7O/Qpeg5rqdLGN5GtirdseThSOQbDBV01RDyVd9iQKqVsZNUuJz0fPc0hHYDSodh0FbRayMjRTk0n6IdgXuCzgYhCgGnwkOiBQdhwqOo9AcxgbrxHAFCk+WoRJjCc9T7oJY1dKq1uXsIleXbsMkvYhBsCDDMYk0GSm88XFmYmPBX0tk8QwwIJG8CQJu5DBYESuAWWYCiPHboZcmNB
#GYBIs48LGbHotoFayFUFzDJxD5CH4ZFnDWOcpX+mMT7Dan7kCY9rrglynwPogCDDKWCfhsChMRgTgpSl6mzmF17fzDMYuMyVAtWW6zvmFecY4pULFmDAL+G/b3Z932d9VNru7gCMeiZWesBL7xUMeem9fAUjnHX02Jfe7qtBBWn0rohBs7c+GPDfvJfw/5d/877ZATIDZ5NpXt9kl08g/8szobX2ml2fgQFBkr4/UUaVg+qEiKvsMJyHOLg2G0GjOXi8kjRetU/YaVpQuQSCz65JfKu0MN/a/eNo5ywFQf6ls5R5Cpp8pZ/26xxEqBPmgR7qb+bw5tVgE3Oo8udYfxVcXdt7
#iy2EmCDlp1BkdMIi2IJD3FnjA1F4KwqfIRh40itu5Wd7Re8u/B2e9EMezwkm28MsdVkBhJ0Q8IxwucVGmE7rdIEri2ooCSqJxT28mYZIWGl0tQllIKf5EnIpGASJuZOnFrtcNFzJBT802z8Z/K5uU9z189GHhKOgPgpQVJCH77K+uJ+KRMOQQ7oEpMYcQKhy1jMAyZFYftsAn/g5gLOUwe4OYkfcAjD00nm70+LjmoALJWbWF8IQQx+l4/uv6kvIDEUNb0BWfyog2JjtOJCtBJiMwcZrjmSqA1LWKlQCyp3WGmVb1yelJgN9cvnfMv+nTrt0jeq0pFEfCMu2qmZ94BXEOEBM
#AP+RKZTO2CGT8jZP2HQBfgXweBsmCVo99gA2nF1bqgc4bU0VJXXrk8oYt9QpDrnpzVDX6b6lOGj2XrHt+kTHUN4qBrvgLEt5rPTpzh01EWapXLY1E9f0fIY4NrZ5J6acIEQRzTYV66ZVC4NBspCozmB9potERRHHGwktQlSKdxwKyDpxoFyGGXKKVgeFNlrjWyRi2gVkCMUqStNQrG/atCfBNnVp4V9bz8Kf+wk8gIxYd7jMcadWheZFL5+E01vd00hMG6ZYCPiEyNE/5RMB8XMsZTQOkyG2daOHMaTGQ3YVB9K8pqf4Hd/QRoqDE9tEdk5Q/l4scgxf4yB6wNbPkB0K3eRE
#GSEN7BQP/NI93qNOvAMbslUOq4YiAGVRS4C2QY7tqXwG5S7IlKqFThfk+Z8PXVt8dAZsIvAYolJVlFEAkQCsAquvQMa9jMVCNxB5gDWMAQ9T2jjYr5U91IhDqouJLW4owFeNJM+5R+KYcEE31VRTSLXwKPEt2uUMU57C3xccO0JNjx0bavj9D3U73rqCKp6SNQ3bnb7WvHZGnQO6YA+TmiGmG9Igcg1vjiWgcLafgiOVr3/iUQh8ipHI1l2Usba37tJMy/6sj75mlmalP2NbxrgpEAU93HMOAO3RVvEoNMfeTYBrnmwh0SLdspyUjbSyM6yH4+FT0cx1oshWtW9obEJ3CZ3m
#4dAmfjMbG9BIy6Hah8rQR0dnyh4+02kXJhHd4iCs0/0IInn80O23tNhqpw7FNqvdLe3bhmRnSDIuz6z1t4Kh5kGiZrEefbuQzAIH5RmUfzHSUcU3zWcwCnOo2AzrerJObMjM6Q5KQZL+0OeF7WRpzo3DdpVyW6rgWllhmM5CjQkTEMRt9R6D/ZTr2gziRcFA6Vb2jg0Ub5V+V1Y0R+3H9swLFr0Zcwi1ZGdTukhQpVI7onHRqYda7pHRItTyqVjo/v4yVPqOA7WO0EpntCzE0DkVLJDxd/vdD/4Rpeh49nYmlAKBDDrtQqjv5XdkFxHGPwoBAO4m15CQYdnT1WflFzMNWezk
#cFN+YcHs2oT7G3tKbfKE6rEP9d1ZkSMw7ztGsZoteTIkZiMIWhEktCJx0gvsndUDRk/ZdMFkiTAmgCUMgMBCLsKAkgAZCkxZ8egWOITwxoMyt5gxbG7iuRWKprke5k7ejNZUC56IZkAjIZAAvlhoM3J9fg+/iH5Wys+LgG5AKUEd37TdaimIu5ZbQt8UGKMwSAvVL1NUE3R6bFZyl3Iji0OtOP9fF2i6c3ytgbVtnm9F2rKSnooNJOe7sei165F/HVnodaeswV4ru5sKBw6dOvzaixtWteXIGvS2Akmpq01IcgzGmgldp4EHuPcTtNWAGjHZBPdKKf0TGXpMIKlKwIw24dlC
#PV2L0D2XsiDhEV6Ne9CFCbXj4WGugCZXXqj8jTn7dnFtAz8FzTqQsD4JSwPOR0KNPQ2LjwPddkOz1Z49EVOJGYVBjoJ4x2Q+viHlE5kO7Zr1hQ8Jcqe4o3IYKkwhxyIS4KmgJkK5zsAv8LIHeQ22vAr6BjYBCAsWOoXJGou1ZlVotAMElT5adR0MYtWlwONp0FmxABZLdMsEzyW1iMozXNQfapTPOcIiKEJX+hvKbFgEz67V74O3dQV4l6wIHOlcrGyVbeqQAxlFps7034hYpOHUxzvk1i0aIETmRuVIUdGbG0ptjuk3riejV1rie3snCiuDd+nRMskeHOqDGjAUuKD9YT8I
#3MHteGnq53OTMT55r95N01VRG+gdusRaIM68XYdmJU/CuIwWnpn2PME9KTxDe53oqoxov6yyYSk8n58neaJlNnFUU2rHFXTJkKbTqbZM1+S75R7n2sFdSy2c/4/bqqG+1lKLiFkLlPNaoGzXiY54X8YwnlQCRUq9OjY1exoRe23adrgtEk6X4/Uxer0FPb0Bu9RTllS3pobULX8lyZpRVQ3LfuySa+zv6WUbBtyWVIAQNVBXf+HhXcXhr7nY/LsfCE1YQCn21en++Zs9QMWvIOylt9jZoirKqWTouBvSseABCuFwWuYkWB3l6VRsTDiKH1qYLqjtaNjVcmzHt97mtB1q28K3
#lUPZeBjlCUZYxfDiWBC08FqwqE+BwjiQK9N4A2py5dwdhdpljluxxMfAL4ylS6PcsGuiNBQ25qcoun1Ml6WKu0nNn0X9zJeRQ1ewn/fPTjWvzq+hWlSR4aUE0lT7b60qRNekjFaMMjG/M7Cp//pfWzUXO9TyvLTiLGtPBbKtvQWe6dIVih0o22Tlw7cgu+9qKokqKs8TLBUqShBGa2yZQ06UpPIuxF/pYDfcMUDdATb98qG2B8V+Pjv1hJpCmRjUDfozfrdXKos8I5LT4g5voSijpdrN4QMZQzGbjaV3qieJAE3hjxWjSOFzG6pb7NjK2vgAXggU2LJIG0qzRTmWFtqxrIc2
#ZFgyR9fKbrqtdmLTSuMzdITx+5PLrsCqAcWDTTAzFU8X/EtB53pH9wlsShEZ+s3HkZ1wUwYTLfwu9Y1KmO2id4MQ6bFvuiq7N7UKz7aF1AgAbYVnUfSjueeV123HVyYjNr3EDxsS5Gvk0O0ZlkllgylqRzoy12kwzB/U5je05vx4ofOx7tyFOyOpx46bw+gul+kDt/JTP3HwsDQgqTsycvq6t5W+7hYzPzICU4baiZqb1OUCR2dQOqfhJM+Erj9jbAGSyyEGqYSi3eTB3P/n+FNEhy7oKYX4I1IXu9CMRHpXsXu0m3nKkwWti2a3bU7AHAZKyrZrYGFFTPM0zB6KP46wOI0z
#yGGOCKdMB2LgmwDd7/wn7UDJ8Zet+8O/99zHsXm8D4/d5ADljufQT/sGPBL3sLKlqZGF9XQc6l/ve//Hvd92vP/5cPPXwVdQ+JSe5/SoKha2rlmMoRTvpRe94RYQ7YPZoSoBbem2Mn5Hw54BTUoaeVxeXqaGrosn3i8SizZg3/R0m51ckArkRP8PUEsDBBQAAAAIAAAAnF0TIg/VOAIAAPkEAAAiAAAAU2NyaXB0cy9GaWxlSU8vSW1wb3J0LVNldHRpbmdzLnBzMY1UTW/bMAy951cQSYDYQG1s12Id0HXLlq5NgjloMTQ9KBa9aEkkT6KbBkP/+yTZcj46YNPBtkSK7/GR
#9LteB+xKs+/jyTQbZX7n1mhTKk0GULLFGvkZ5GpTMhJ2AwUyqjSCQSIhfxgotNoAg+tsMoZCWA8hSQEtEVhO4gmhZJptkFCbtNN73ykqac+VbFCSLAT67fG9N0QtlwdD2pof+y72lNHy7LUJn0vMCfmdxXCRL6D7Nn3T9Y6xf/pHP3C+Nt6pIeB2Q0c8CRDQgkFyGvsUbB9eFBAlUtEJTqI0vD5OQ9pxk7dbtNRqC90hs+gcrIprxfiJ0v0oK9eCklOeN8iKuE75peNfPfiMBHmlNUqCeyG52hpYVGLN4emAfN+a9srZO8mIcDPVqkRNuzu2rhAGX77e3J7Ps8lwdn/57dP8
#VuRaGVXQPMQdz+ZXNVQTawDN/oND3MtUKI0sX0IU9LAN8x/aOHWDV1qTSvCXVYCtDR46upUraf0qbA8bSXy6oYMvLGquRUnnw/rEPLQAY9uxj/s7PchWooRKrqTayn1FaMkImE1yQMCxENKWzWYT4qU/TaPxcX80DCzrlukhwx5cLTFfhSIBk7wduzCJwvbADirj9PsHXDRDQ0njlFWla3rkE+nrAsGw1yWpDQdtEfsmjoJH2lwZcV+CwUdh3H/iVnHUMiNLd7EbI22VXll6A0hcAmE0asWPfFtOcXxSyL/UMXy1H5ec22FofjFwVEE4bphmOF46fwBQSwMEFAAAAAgAAACc
#XVSLFRVSAwAAeQcAACAAAABTY3JpcHRzL0ZpbGVJTy9TYXZlLVNldHRpbmdzLnBzMY1UUW/TMBB+7684ZZWyiiaCVwRoU6FQgbZqHUxo2oObXBqP1A62s1LQ/jt3dpKlUCHylMTnu+/77rt7dTICetLV14vL5Wqx8l/8rMQDWhCZkw8IBQrXGASLzkm1sVPAH1nV5PQOmVbO6ApqYcQWHRo6bVSF1oJplOIQqeCmFG5RwFbnmI5CybfvVrOrxfJ6cXnRV70uEZwwG3TQWDQgVA6irhODW/0gKrCZrhEEQVHagSWM+RSsBlfiHraNdbBGyEptUUGhDeADmj3jSPsS5/wJO+lK
#3TgQxKnCzGEObofiG9AlKghtQUreZCUIC1oRMiJBL9WeCOaa5PFXiG+FrFZfgtCQQNKyVlDICineaUqEeTo6eTMqGkW6auVFTlatqPDLJxh3IsNrOPvV54y+kLJ0J6Lf0Yv0efR00iXgo7PTiT94DLmISiXRzkqhNsgZx4WoLIYOkEAoiN3p2PeO2zS2mZG1e7nkHzb9iHs7gScQsqDgNmQW+h4iIWEbCKkstMkSEjLhJnXx8+Ahm87aSEreVp5QDe8jqRok6H29E7hp+3TF/cDzuia1WV7uUUUKg7TeCuSW/BBmCwO/Q8zXYkjYTAeQWpZDQPFTofgfsMhEaB3pB7WWypHl
#gsCUveSmr/cgHTmrOIqJrBTPSHuHVyHLkpPEXO5Ix5z5u7ol/1Lndrqpcra8nwS2qVCg1/dk6CnsSkkhLNb7zwvwfmXyBjO9UfIncjgqsa4Gyo3J81Tt9R8S3Qbkd4dsQmxCHbgNeO48gy7F7Vrr6q79PMDPtu+6aPllS1LRAE0Z0hDwlLhlgnrLakJNmtNiyIQKPETug3fa5PAWC9FU7n8s0OHm3+21eGjyAx1OF9taG5fw/bnR2zlPcycO//xEJuSfS+HKCST31EmIp3GfbUC8n+y0H/lnBzPup/mCtihPckB/ePaFUflDj29QZFCKqQebH3qJm2OQZlANI/8xC1FY2tFk
#qM6NkQ6TD5pGL7oNAXehof3echo+Ces+00h2RNN7y6srmZPZN0bT+pzpijbEbC9UnzqAO0rl1G/Ka+3lTwhkITeDTZl0Hehbw/F99b4/fxO5bFxN6yWKjhJ8Z4w2L2EuKEHOvOx/EfU7/wjbq3bSHkePo99QSwMEFAAAAAgAAACcXcLhxnLyAQAACwQAAB4AAABTY3JpcHRzL0ZpbGVJTy9TYXZlLVRvRmlsZS5wczGVU11r20AQfPevWBJBbKhE+xbcpuAmNiTUsYhkSjGiXKS1dUW+M3frryb579072bJjP5Teg0B7uzOzs3tfLlvAJ0p+Po7i5D7xf+4kaKSo5B+0ICDX
#aipnSyNIagWlsCWJ5wqBNF+O00F4DQ/J6BGmssKoVSPGvafesJ/2n+DWVzfIaYkngIUg4bDsnvMcY8DIsaDyHUqBlqSqMRw1LDjjvHYoNne4OKmdi42cL+egn39jTgzFCVxvLRZOCmteoaFUhw9Wqz3maJzG4/TIpK0lnEfftK5QqAgCMkuEdYkKiDm8JmlhbSQRqs+gOWrW0iIEU1FZ7vPya2u6VLlvIRErDFPtWoUXz7EQRsyh3fBNYhdAQtMeCsW2abO98aSd7JDUzCcLaus/tP4TwZKRapYFe9f/CeC7OUaQirJgbzzcwKeP/q5TA5HZ7jp0Jyik4RkwECcmi0pS6EiB
#vwYVQXA2fDmF9qGqAy8wWWlZZJPdQO5H0d3+Nut2bw0KwibyrvTtIKM2C15Phg9h3cShnVd+HRRyFjl54XfJbojKa260QthXuS7YRvdArvnXGG16u0mTXjS8BmlpVL07PlhLygXl5ZFLP3iJsEaBi4FgGr+obrcQrhreqy4E7eBX1N/krJXJoiFaK2bYuThj9FPbUb61/gJQSwMEFAAAAAgAAACcXVfEFoJbAwAAIwsAACoAAABTY3JpcHRzL0dVSS9BcHBseS1TZXR0aW5nc1RvVWlDb250cm9scy5wczG1VlFP2zAQfu+vOKmVaMUSjWdWNKhAggla0cI0oT647RU8UjuL
#nUGF+O+7XBwnaVOG0JaHNHHuvrv77vy5X9otoCsc/7gajsbnY37LruM4jiQaQCVmES7AoLVS3RtYJnoFF+PhFVgNKxHH9HH+gPPHmX4GoehFr2Y6yN7mWtlERyZs5UFGx9fHl6eT02v4LtVCP/lgkweEJ14C+yAs6Cdl6Ak9/k6gsUvrwmhVg/P56tlPnFuGEFLREgjvRatRRF+lVtvQN3KQh72kJDLrGv4ShU0TDKwOXHacbIafGkqZyIn0XFhkTtJ4kT1u1jG8mYxuJiXp47WxuApPtI5QqBA6SxEZiqUTkOq3iGSlD1LFqT0ETTQlT5KsOjZJMWy1j1rLVHFN3MR1UFQ7
#0b4kAy8cNBaJWEHXJ9DJu/CpXDAVgivLaSM5Pb7zTS6hGyht6wgQUCnby2GRYs/llV0JEsHKccCrr03wW5k0YWTUOAj+acNJKiM/WDAXNMLcqQR/Y0JsEg/4DF3X5vMFBEfeWqql7tGdJslQxAiJR5Mz0HE2Awbsw9eXPOmOBzpn4PwLf6LuIllDt8M750qssugNhYXfcF2rrghGaK5x4Rn9ZAgVsJ63L0lzjgTGRUmVomN3q4i7EmmaBXLfWqV1Mff9hpyr3rU8Cq9wso4RAvwFe/eJTuO9aoEMLwn4oLZUMkZ7grkqwG5FlKLZhKj7LGkXZT7kG54VXWn0aWjcXeY+5fbB
#wLeLaXEvhzAou+LIOoSi6x15CI4bLrxflF2hv7i2Vzpyf7/VbFI+IW2XHQy7WrY53iyycPX8fKDkjTKL2LWc/WMbrpEUwW8xks8FLkUaWTCWpLM+O4VVIA3cOdHMjxQTFgoXDrJD6UQ/T7eqde7huWEbUut+VWZ20Pm+oBknbwYdY3bioNeBzxsxKyLXzgW81Pw0kxsYdg96dLjoxzQ2GwriLHm+/yqwXJWzyncOSbM7R3YoQ82F54DnakDxLVIHLWUy0lLZvQ2AUi2QaFgz4RszV4WdNmgWO+6ErUghGxYt2S1+fBb5ttxKI2cyknbNJOzxe4Q762Am8kjVQX9DyP7BEL05
#SC4bfn2XSHw8v107q5ZfbXf5A3g7lSKd/83PwZukVLZd7U/Da+sPUEsDBBQAAAAIAAAAnF1sfHqZygMAAIsLAAApAAAAU2NyaXB0cy9HVUkvQXR0YWNoLVNoaWZ0Q2xpY2tCZWhhdmlvci5wczGtVm1v2zYQ/u5fcYCF1kYiofvaNcMct9uM1V0QtxmGwCho6RQRVkiNpGwHQf57j5SsdycZMH0SyePd8zx3R/LDeAT0Bat/vvx1tVqs3Mh+M2NYmKAGnfDY+GHKwy0oJu7Q15hiaLgUsMGE7bhUYCQwASzLyIy5JdobbjfyEIyKAFez69ny09dP1zAvV6pQXxOszMEkzIDC
#EPmOghtaupe5RsAdCgMJE1GKqu90lmX6iglMW14zOwP7RJKDHdd8k9aRyHvGlOEhz5hB4KJgBxW7fpDPTJuVW8boyOIa41ozAh6jQhFiwUMbqUoWmUJSKtfpAzgtMXpGom9ZRJhWhplcz1mabli4raMIkJkFyFIIy0WCv5PWJ4sNKmBdLhTLTuhgNP5lFOeimCxy7K9shucW1OUxn48uGunD7mFSRb5dPWiD98HfXERyr4O5FEbJlH4sk0t5WHtHTucvbyJ64dblbO2xY/oa+0jLtZcOS94w06HimdmkMtyuvXxAOLgAT+RpURnTQusxfKOSYJQKqXOFtn5Dlhn36+qGiCMp
#qZ11xSqYRdH3K5tJ3C9tWX7G2FzmxkjxUe7F5LGC5TzUyjkvGkWE6rw9idVwWv1VPx7XLjkUUmvK7kVPzYXIchP8iQ8byVS0fv9+oWngwJw0JSuL23megk/pbkFqf/9TwGt+l5QR+zR5DJMuVZ86vcgb+ALhVCEENyzNcQqPLQpj+B0NUP6Hup463RzPhnYuSuN5bXsBv06mLaOYOpqahgCHCU8j662uXmoEmqMDoAuoYlls8rl+RTOVGrgtwY3FxlNuHsDHf+HtTYH17VCkE2TOLkpnvQ1Po/aoI+ZvBJGIRjwkLzJ28tl8lOeLPXbIIMyVsmd02D3fHRxrv6D6P5Cm/k/t
#tXJnY7krua0PWnn3M7UE+KkZoEcC5sJYg7Ozk/L3dt16fO0E/W8FNkjL4y8I+xoYxSFxMl5HqhdDdnLpoteYfboj3h3LrOm5udAwt43YtBuC6WlD1+oR4O2SmYT6f8lFI/B5x03fCanQc8EOz7kYAJLIPI0+YlGlVq1C3GChnfIY9TeNYVWeHP0To7hT6aqwA+p5JTPF7duBGBvsuarLtiFJWcBYMzxdsY7EYKnUDGy7CGm6ZAeqYrgShy7MU1jewKD5a2KNYcnU1glXPOSYLt9ykRXUPo7srF2PMGY5dbiRd3ek0/GJOVAiwR+lB1LYqLyfAYV0o4tOPwygHJcProGDrXqX
#1i87m1eBB0LI7+uYz58fdfG5DU8B3U9fcD8vnh+T6XT0NPoBUEsDBBQAAAAIAAAAnF3D18zecgEAAIkCAAAmAAAAU2NyaXB0cy9HVUkvR2V0LVN5c3RlbVVzZXNEYXJrTW9kZS5wczF1kk9PwzAMxe/9FBZMAg6tOCNAGgPGBIyKrkxIvWStu0Zk8XBcpoH23Um7sfFH+BA1Svzezy893Q/AV5Q8Dx/iZJC0u6YeUWq2DhYVSoUMY20LWjhQ87lfGCEnW+ppzViAENQOoVD8AjMqMArWog/pKE5HO81k6QRn0QWRQWUj6JTK+D5vYcGbwBzZkVVGvyvRZMGhiLZTyJW1JDBB
#YFRFFOyfB2Vt8/ZOHyVc66YO3aVHuPcE8NGaCi83X011dvp4i0s4a5sHvjVm8meyhDBWUsHBzW0vPckSKmXhR83udc7k/C7bpJD1ama08uQFPUQ2qnCGLot3+gcQXjETd9eUidA82ILoEg47tjYGQnz9jXX0jbipMWvB8IacwN64+zgcDPsnkFo1MdgEzyis8e3f8Fy0B+E1MU6Zalv0yBDDMxpDix823L735km2J6sd9NeFn7RR1/8PPvk7Pa2kjaGd6ThYdzdrriSvvg3112kVrIJPUEsDBBQAAAAIAAAAnF3KO3HJqRgAADNsAAAnAAAAU2NyaXB0cy9HVUkvTWFpbldp
#bmRvdy1BcHBTZWxlY3Rpb24ucHMx7T1rc9u2lt/zKzCOdyVNRNZJd2e2zqZz/Yhb3caOx1KauZPxdCkRsthQhEpSVtzU/33POQBIgAQpynZ7Z2evZhJbJHBeOC8AB/Bzdh5EyccoCcXGO1qtxjzmszwSib/KXj57zuCRl+lnbBUkPGbzdUJfs0OWp5GX5UHO2YLHK55mQ5aJNI+SG/iFB+ls8c0iulnE8C8fsmC1YrEIQnq9SnnGc7YMkuCGL3mC75OQpXwpboOYZTOx4v6zZxoZOwpDb5JGY8R2Ekezz8d8EdxGImVfnzH4rII0WPY/je+ynC99yVHmn4gkT0UMvyw4dBFf
#rvf1b4Nn1C+as76XiJwVL5gHQO1H/iibLFLOCfuAfQUy83WasPsmGP7l+P30VxCbf5kCIyASnn3qfQyyURLynKfLKAFIx3wuUslN73qgGMEPMnvOl1MOhIyS1TqXwEwa5evJ3YqzC5FzheaOeRfBkrNWVMz7OYjXnO3PgzjjhFQxUtIPFPxymfLbiG/OxTrj7/g8P17nuUhOxSbpl6Tu54so81vQsTesLxuNMgLPQ+bx35geqot1HAfTmH+aChFfX+8n8H0giRo8uzc0AMbyFlicCO9CpMsgjn7nIQGcii80ME+gCY8ZQOahApcQWhqbY/2cfbw8Y7m4uYl5xpB75n3PaGjY
#lLowKccFgI/Bxtg8SvlrUMEsx5chz+B7yJbRF5Ts92ymhDxVBuKXY9WFNhgvQzHsbuUIQqM8XZdtlEGUD5VGqed9FwzUAupgj/OY54WlX5KX0H3ro1zg32G4h2WnKMmv9yciD+LqQ+kIeUiPG12F2xVIiMTegTnSpgzeJqjzYWdh240kTrflWrCL4SC6NFPtpDmx3tP/HL7WIUl+O4AzlEND29qpzU0oWKbyfFiFoCPeGKLQUZqCJuyoLhP+JT+OxewzqICGgR51+LCupzybpdEKSXsgBIjAI0sL93kAYnvDLvjGU2GhAu+ch1HgHyXRMqBQfrKeRrO3gRpJ6u/DVwjD5yJE
#UD18+X6d92SDQAruDftbOTg9FEJPf4OxtKRTNjMY7lnNjBdla2Ku5wBaci1VBb1TMFuA5s1EzKJEE+n/xO8yS/PyKQKSbz9h62vD0x6BktxyBk/Xy+QQMhlwtmIVzKL8bshSQe4lFwA/jGb4ewieVepV/wDArlffBNlsyF7+F34DWSffgPedDQwMoyQwcUCOFEbLIZPJDoA+KNqSHSE3ZEJSOIcogBPqaTIlGQvSG54fJRAmADn1NjodZTOeYGaFLumA3SvjIlLvK4Cm/nvJM8B56ZcUle0qlunAf9AC88D/1gFzPwCF3ElvT8UaDL74bkPyJ4JcSklV5f3pOqVuhg/RiPSr
#68PDhG+KVGESLfkYclx4fJaK5XkUx1HGZyIJs/6rg4PBoIJB2tCZdj1vpGmZquhfwaBAlpYGSQYqvPSP+U2UFBzVkhQpgStSxKITkEP86RRvKNEPmr0fWE92ibn6FZ+uozgcUyqOAf/Lju6QoFzvFwBLJ7Yvbek8yMEsgfXCH2s3BZKll5w8SX9QPJUdJTVvmPdSvogKpTJsfQHEk7UXBEA8h2cpt+xDmhI19qKsQy6gUjXq4h8Hs883qVjDEy/htd5yTI7TdQaswFjQuID8YMpSs1GD5xdvFHyrBVEqczxAZcmQSNLIpYEAtis+54Bqxt/+toZgrNgcWl0HVTrckt6PrEYV
#rxC9eFExWvm/djI0OUQ1KgfVYLelqUYvWbeJ8m445SE1au/LVKNEAgO5TnLolMtOhpvzXm6xBPSRT6b7/5ezh5myHzJKl13JZp85evJsE+Vkia3hyc4NvuJw/uIDZJqJ3huKZmcHZUPjsd3eyg/K9qPwNMpWcXBXtNa6CvTJVLNg8w+GROuIQ3x5iE9Gy0OV0DsjqYRZF5F/EoN6K49meis5FyWHJSmxMhMHIJhll/0GQCskYd5Fmdni//WM1rN0q5KKGW9NsTqVymhLUq0lYETAc6bCiFrSYUvyVxAbc2QV7JMpuYsUgh18YSDlqQjSkCUwA72RYTjLg7sM0qIUU6pyTtLg
#Xiq2bkReK+w0gzAcjPL2bc3ivNHRSUpqrr6h9acWNNcVB4sf5b9kTCgfdwjk5UtDteCpIR9TWGW28N/P6Xd//I+L95fj0bhAerVOMgNzsRaI0+51xsAXLFi+4DD+MOwbcj+9jEEWLFf2UB9Q0JlsPtN+SWqRf3l0dXT+dvL2iknPVaCd2CDr7QvurC5yMXIhYrRVogup0MYE4/bs+fe1eFCudjoYdIeHS/yOKyX9c+AuyEV6N7hu9Mby5/W+/Dl8KJjGIGT68uahcuvG/xToXH0Uyf4Z/EBH0u/VG/UGFSBXcrl2jKu1J2I5FW4wtWatgMZqzrUVlGrYCsxygtsAmvHJAvoh
#42khiyZG6416g1aDkwOYkfLuXaD+ZixTKyt72o5yCOvSrhbo/EXKFlGoOkEPz1oxh+5y+V4Z0enb8cnV6HIyen9hGY/VmIkkvgMT/MwRfQIOSUDCyYKcQZwDoxaJtK2opA7X+VmUg/kDMSEv52aQFcOcGcBB7995KojyKM9wmbIYB2IJoKV8DhPjBUSO2ygw1LlhSAokmwVP+C2EGpRBuT0xo5AxWwTJTYP5dzb6PycnrKPv0J8UiRYwXYbUAcAxheVad2U8O3PQMDg7cVK3FCtH1Vomc4B/1rywWIWsx36TvqZ5U32wSZDAzg+0wA2zyFhmRt5PkJQ6vK1eZO0xT0qiIhjv
#DPdBIF+7yTCXt16aexpOPy05bfC8zpfGYNeEXCGsmrVpgThw+T9HWTSNYrl01KNvMe/VZ811nfG1gFRCBG7qlXMq7BJAwzq5PZT6s9U1NQVDt+jbQlQH99e+TtdJzDCJi4NVBrpVU96uAaseeywXL9Q0oXTRIGntAUZohg0OukkyO277PNZrdnJ6Tq+FzKFOObVubDQyJkHGU3tvEOmBmIrREiUZqnlvkRRsIpg3yJAno3auHAsPXzOaD2LUzlHRy33Aclpv4PWxddV89ipMHMUx2mG218HMDDlt9XwN/TS6XottVkk8Wae4Nof9/iIqDYy7EDqhpeu/kM4SYROZXXzAhGeQ
#zkEKBvqYNniCGfk50LyZFA3kg2r/Y08SwdZABeWde7YfQOhVLyC7ZO8RIVL/pK7ANOFis7p7xKxbddd2vlyt4b/VhswYp/b5wxXPRHyr/LEhNSXjW6rygLTJdsK14bJHALXKSdA/xQNj/2LgE5CYevpEnlet/tnutyhmUIsyRetOyrlDJmB6W43TxSyJwp+k0bKvd33oRzc/3uLDNdZe4WgNZ9DuWIuupvczeod8HqzjvOLZPqYRRPmPQZrgos3ehyTlM3GTYCmPw41EOJ69fRd/PZ+NP0erFYLBuanq6O9Z6MyBdDm5QulHya34TOmHrDh5ummh9L5TmUnQStxZFOc8NZpQ
#RYOsfjA70uBe77/9MovXWXTLTZX/C+ZC1VSAABTEOPPsyrwJK7/+nZlMqyYDq6sdJfW+j7tjN6xSlltiHP5fZp1y2KnAqGH5rGF7yerYqQCtqiyFF5MLxwQa1FoCzqzZSZ7eWdnhj1R1eahWPijhJoOAAKSrwHBRaUjRt9ifoIrNAopVd2VwU5ZsDZu1uF6lQKVPMGV/zfZnxYDY1QK7K6+lg49RYhNQZw2zmTPm+83kWYsHhSRevKgou/7Un963mMi2AjmvqBI16kVlTZoaH6+o39KkGeZh6BeubepK3XJlnVbrNvYi/r78jtqq9Lhcai8bSVCnMjTgkGP7TXUd9bLaqjeo
#gngXZBhxwpb+uklvUHJUUXEXQV+V+e7PBiCcIms4vlONyqpFY1RKjf41g/nAVG4BSjn8HZ4Yo0QSrJkNGFYQj0KShwThyz60D5fVht9iQuE0Ke//DX7IrdIM9xU/QlLB9SboVwOfh9s0MFIZ2/+F3Q/MbTd270MueME3J7HI1invD9xKgoLGfF5ryqFcT16Ti0SboHXiW7mww/qLACakwa1yTSVMMh57dM1FC1zdMZYt7D29McLT3H5tl1ZFgXaRWh1bu/ycMWceJUEcm368xfObBZhWjewM/FwMRo0Z0Wh+IXK1cGaGINYhc5GAfo74BpeIzW/NGfqH0duYSvav9xF9p4Yn
#Ukw8NbOYMgM3ERv193I+VZbjayD1uls7Mu5j5ngpskgXZlHiWFRUTcRRMqPy6b4Bs3xfi92XAouCZbXYwZAdDAb+P0pkWCS/Emn+I8dzDlTHaLDj/2y9tmksuxCFR7N8HcTVhmoS/X4+Rz9cA4/F6WDN8rVpmORvUMg4/aNc2pqRa4sEX4UNNBc2gROxotIhU55ehSS7x7HIc7HUnbD/C5PXZ0brTCstHhHQrVVNENl334ToQcOKrAcmu+/R62QkmirTqD2KXcvfSLUq6Kj6DhAhMKlWOSSsBlkRP7IWsRymitD6VUX5BperXygmjWc2VGuw5ZeJsAe9/wkSmQXo53nwBfXT
#omQwcLqhGa3OmsnkGbilaQAakwuWRcsViHuaYjoJui+I5XLoSFuP8e0IXiJxfVc9IsZk75Jq5SwLt5xUi9dQv+gMWVbdOQo6ZY0ejCJYzyTlXObFIBAIYBJ9v4SFoDaQpHGrFK9e0ScDkkTZmm1aPrSqQ3oKKgFVhuLxXCmyjYG15rxtq0fvRAABDIJwjMXOOFwhB1cYZzR/CMKQ1pWiFMefp7qsucwCQSnybaUbTaUeJlaVOcrTX5lYpzOORSWg7TtVgqzEak3r3rJQxcRgFoVUQaLXGCUwJYpjCuqZXlzS0OdyeqDKWYDlIGf65AwvF0Ip54k0ILmXD2NDB94gk6nhfScP
#wiHGkSw3F6mFV52U08XoEASxACBRquscNkAH2Q2qhAPhaLmi6r1kHt0c54mFS9D6MEwMImpUMAvZD1ebZMEcpaCJmgn0D7lLoO+iDDwP8lWgOEpKDECgN+dYKxXKkiExN8QG+gLKbXJX2cjHk3EIeyLK+UW3xZrGypwn3OsvDxu51GqHvXqXdnTofs6TNbpmSMzs0Tb6CkpnP10DEnukKusQpXwxV9bzID2HKUq+ZR9hsouuTK5puaRQTo11eSHk4agW0lIY5MAB+t7gFpQade81E2hhmyiTRoFBOGDTsmr7VzFFZ/SZ8xV5pA8jdCQr0B3wWH4l07QptWYRl5oGLEkFKqy6
#wzTYqMfGHLfao5bSVxtYlfLuU1AWonJd8lQaOR5MwBnlUXaXzJhnCfiwylzxK440q463PjkWkDmBYcmSYAN/fQb0i87LVB0uJefw5SyNeBLGd3Lt+b5SdesVp1Otdgq/S9ebt6uL4Szp1pOu2qG2BvX7McpxJb9MPu3t/3ph1ylfxeIOswcAEt+BPfUGLfUDRF3FAGsz/sr7FnBlquA49jfFcwnjYM7x25uC9isVSLNPcnMJ/DWQH5JHxdYgUJH2rg0YenmjG4z3yp3X4XxIMqKmGxzZWkNR/uAk5ThTx2Oxuoj0NVutl9K6sfSbam1ThjVgd+AJMJPNZDaSraIEUgdyBpjI
#0Emb5MZXFGLTcfQ7DvqroqoIM3C1ZBnJUuCKar2m4xF2GfKK5kVFw0/70bUxtZmVbrL5vFMtbBjg1zDjIQnRLuGbQuMrlvaV1R6aZyfw3ZFRL190OLKL6BuqkCUMi5RyORO488c8p6PktRz+qOhk/FqepIYcFoGZJ5oqWO7rsvQnwY2SuUW/o6W1GYDty5hTbzzO76QXcOqrjP3lAiu07V2b085jKo2nCguWis0hszXcyN/+kAUZfzCzrOUPTGrZ6NQIALSM2kFtfkij0Oq2hZUJ0nglNpqJUhQHHfWUjn6Ap4gSmtTiGv8BNAvzRTvSU4HHRqihhfflw/G+7IIX5e1G7I8X
#mCajL/gBsgg0ZqtXz2j86uFUvuokHVAHJ5XfPhzxt10Qj0IXWlSkKshMHVU5GLxub/By0A3Qq22Avh2YK0WFDRlnktCubVurBtkeBhc8aNQsRFCDFcxi3sZxBPlFZaOlt04UhNr+DIToKFBnYbdCvxTx3Y1RwFcDIhcYs8Y1AHqNSZAs5gP3CfP/DDKTg+F37D/8/xwesO+G3/UGLRjGecrlmZneWRTHveamLTtP7k196g1kLkUSPkocCsaDpaElAT9JKt+xA/zdJReNartYVMsGqdw7lHSLG7Z1tkh5a165hIeUbdX8UtuNpPDe0GE7QbsvB7OSAZon8PZTC81P9qnAzhaI
#h/eQ9Xf8BloWXXg4gWliHq16jYZndLsQ+faemimrp85WHX3c48dzPWTF+dtainOG53k2Iv2sVysPDxH+JFqVac3eO7CodXDDf6kLcq/Uysb5PEZ4gAv0SDfZL4nEXQjDQ+ZTlSh2iBdFaWu1uy4srOWUtYbtGn6hSpeqKr0DnxLPkL20mcRQ+QgmsbvFpKu8Wrdr5xGbuHgssEhdaEO0kzgQwBA3B0xMo3Z/2y6MUWiJwp1SU7NmSexRr0IOe9dVBLYUnDh2EsMoHDIrNaAcwjpPW5hI7UBtQwepa91b41B0bz0K3W2L+Ycu8X5D/UvWGi8BKyaX2y4BU6ZYXvjVaNdPgss6
#3W2idCn/4zHWSjNspLXXT8vsKMwKfH8zZtqDp0ajzMVmzmlIT6YwaM8lPmkef5qqVJHhK8dKCt1Ipybx/cpa2payI/x0OyvbdPqVXlsnQvXHeZJ2h0O0JhxH1fBO52ibYBXnaXc8StsEzzqv9IDTtAVc16narQdqde/7QYOSfEhm/1KTf6lJXU2O8jyYLbzxIprn9hWiXuG7DC8WtJ+hJ9Jix9YYTBlY/1PK59fdttKqPHuyck5qwYkuynBMuTvoM37+LJ3WY/4Ueu3Sn8fotgveY/XbBfOpdJxgP0rP8WOUZe5224y14o+7IS9g4sX+zdww0btrekvyVLy95bhKo4uK1Oax
#dRfNG8dmmnVbjWKg7GYKtLW3JdEKELk12dqdmqiOzruiGq5XqVy9k3W5esfJXO3qncx59c5ozvS6DF3WuAkyNkPfhXUuuhIkYxuecpbluE5U3LCMRRR3ekEEa+A25d6p3p6WNx0pDIjAXMCpHYppkIlZRb9L+TTz7LMt99a1Jq1XtXiq8kONcMOJDSXDK13FUmwnojBkJQ/uGeI1kEN9M1F85xlHJ9QtR3hVRRDKTPsBu8qP2lHetpvccSe5/VAniDUFHQmwqmCRikSAjHWtj5g3FFMVRwufqARst3ovGj4YMR7hCUg3hQ8o9ypqkTwDZFapAnvCcq51Albbpa7qIfVbYZRJ
#TZCuoqAhwxqaVSpuwK4rBVYj3Iahy7VtC+x4U8r/6yor6jrQbgevT8d1HRgMVS5NA5DVvPAoMwixSttlWHO0st0L+GYscsjkBe3uwKeb5DpcqosHzJ60uW8/clxVbV11/WDHVLt7/jkbg0E47IROs+GNe4x/AW+sTnyqKyc7FA9ZV4q0XeenyCBrVW6fL1cARNporqwYT3BEeBkoXYKEVsz2DqqXN2GASQN1RD6QVeMiDuVJvT8nzJ1KYy+DnJEf6EpUFJ6slLljsyDp5WzKi/peXTq7jEIPGz84dpVj2z1Yyj6KFSkb8/bAKWkjFR0rp8Yu+Jf8G/obBRCtTJFeFN2OVa+a
#HCfBVJmzg0EckrJBr1CMM4GlyQGYZ6LuOcydjj0qTjsNsUXCMqx2XQPJ8E3BCuikR9EZQplxDe0qhUkpai+hwEMbID7lFcB1L5e4DZrz+M4vVBZdOrSDXngsgG7Iol4wIPNULHHV7pd3VIl4SFSrouvlGvRc6rMChXd1RToGKNnLv0KwwQwT0gSQQAJjh39yAKJHcMNlbRYeCqzMDXxLg8rCLV+2q22p4d/YIHkYbS+VLOguXJT7kH0K5L4v+6om9w4MdNHyw9CUA2GisiZa9mmjwuHFRYGlXR5rfshrttfF6hpL5fiB7BueG2WdxZ9NaDqsKk/Z/yhgbPeueJ5GYCOkoVZ1
#ujrFCbB9v3Ju3s0R3gxRIYbeeHhxNswl2asD5l2A1eFOE7SrM18IQJ67QEZKDG1Hbyv3BqgycWkRwE8iZNlwH/dYUXg5UBQyATSBPc4D8IPhwM0ifjDweOdSmdUfV5GK3d9+VZckBU3rjNCorjDLB7HkcSOMtzDVS6kFNlWRu/f+px7zRjP8lRr0XFtHtVHaok61Px9hflxHj2uPnFX3nYJTpURZEecmuWldxBXj3ZEfZGfnHLUkBKCVKm0oX2UdxfxWPSmlPxWdlMOPAYqSBDIxhH/I9rFcGqa6XN7eozTEoY87lkJ31YMt9c5F98fWPetPQ2LYYabaeuy9fnC2oLwpRXar
#/XN2FENklSdaAuUeaNSGxlGDgOFpInnkhW3EGu8/pgUWmeTJ67jUokZQ1SCTqvoiSzNpD0vla8LfMa1vFf29tVJ4/+x/AVBLAwQUAAAACAAAAJxd83WJ8/IPAAAwSQAAJQAAAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctRGVwbG95bWVudC5wczHNHF1T20jynV8xBVTZrsVesg/3kFy2Qkiy59sEqNhk64qi9oQ8xtrIkk8jQ3y5/Pfr7vnWjISBZLN+SPzR093T390zYo+9S7Lit6yYlbfDV3yVl5slL+rRSjzZ2WOnN7y6yfgtu+YFr5I6K4sDtuLFLCuuWX3Lk48sSfFb
#ccDmPKnXFWd5csVz+Cx/XlVc8JotkxV8laxW+Ybl5XWWHrC14BVbljPORJ3UXH0heM5TSScpZuwmybMZ0R3t7Px9b4fBazT518np2WQ8oU/vOVAtBKsX3OcIvklqlgBHmuGrRPAZKwuCTddVBRtl52NJH/AT8tPz6dn5VOK+OJscr0VdLk+v/gCuLi4vmXwn2G1WL9iR4vSN3Pp4Jpl+ixKAnZcrXtUZF6OdvZ935uuCoNkvvB6eSY6myO+RYvczkVwlVbLs01viYLIRNV+OpIKE+v9yX/5PYAPJ+L7e9nN2wm+Hkk+mlh+XuRKrGP2CqszS0dtM1BclgV1KFNmc9YdFWbN9
#kVbZqn56nh2XRV2V+TvQHPArBopLfFUkePairymPpuVRVSWb/mBAQF8k1nlZ8SRdsP7+UmL5lW9YVrQTGQGAR2k/lQCwNbXx0Rv47yRZchfpwCywG1ErARvDt1mx5sCXQawWI+I2bi4cCkpOmoTha5iJQFMKDbxZ8PTjy/LTJRuicWh0o+lmxdmQ/4f1lOf03D3ja49NwHWuNmDj4ENDshYxLSWhiXSa20UGsq3WoPjbBWgWHJbtvuI1Kh/dLQOLJ7cQuyxdJMU1Fx6N/dtEHCm45+ziqizzS72v0bjI6izJiZS/KhMn5S3tjNbZFUJ/iTvbr6s13/FWWtU4hKVgXJxNUbgW
#PjqazfoN17x8EcLrl3QwfPec9ZDkptcKazwZhSHqChR1aTRmfmxdLj1fkjLLlWWp1QTytiw/rlcXIebLKOovA+/rL94nCLacrLEpUCnmP0Wq52Dz30WoSPhbCNa+M+LdztnL5VXZ6ezXVbleBa4u1TQuZvyT604TyoZ8Rj8EfnSRFXXgrBIHeZ/F2Yh/ASaX/PC6ZoeuS6qvc2638yHJ1xx3uy7qqFEJxTgB4o78lRceZvYk1I7NGvNsJtOFi9IqVsToEw8PNGx83Sdk4Ctq4cB456L7BgvAF7difDUsmb7qtG1lBZ1Z/EtLzYWvl+ssn8mya5VDCTms+aea5VBUsHJuSi6V
#cp5iLgLgEugtyxuuqkP6RhaFZcXW4EtUQBkaiFwuxFKuXpSC64USD5oJS/KcakcRK+HwpZx1QiK+uByx0wLK1KzAyrBqsHqAnCQF48tVvYHqESSBHgKhdIFA4PvaDv2qjmouXS0/oJQ7aIUzsQXScPrxLCk4ZGiwSUFvvRJQSRsrO7CpF/1BszJ80W+rPoeSnC6w9ErUDfgYLTV4/sd+W/CK6xpTOQtFN+krAPGmrF6D/2qYz2z/d+uzaK1EYI9RCDEyJW0fMP4p5SujcKl7boE6TECyrSFRSpLAc3bYKEbTBdgvBRYjSyjV4DvoCtyQImM/Ad+rzKMlbj3kGja+pC7OgetJ
#Cp0CMouSHqr/FQL9rY13VisDGYBlxA4ySiCEH34IQoDZYCixAKlnXT88pz5mWiWFyBOpf6zre7KFPCbQ96QgRNljQ4k1RghMZZnUR9W1QCMLAFqaidpaL2lRGWcXx+6aEYVWF/W+WC+XSbVhamsEu1rRJqAGVj9GFeHIUYJhvg2oa/x+5HXBOgPuZAH2JuOt9N+hWimD7rwql34UAqkkbMmFSK45uyo/ydBm8O0WpQ7PxrV2DTw2E0gM2hJhoh9EawFc+JFvXNyUH/kQ2ZNqF3+xOOgJpRHnyN0kBicQ2HbYRaW9DeKc5xi48+E7KTcIAEy/Z/0uFzkplbR0jadWQWk4nGZ1
#fsdyvUohoRW49OW6rgG0d/or+Nw4xbfjYk4eBihsFSOtz7N/rfrn/rZjwXx3v38BINXl4aefDn/6aQDRfReCOhv+UYLV7f672N3plIyh9ZW3elIWvIc6ntUL9rfDw20rGF3b31B1ygrOZ5hndHGSMJHc6MSjRlq62Dg7en/07vX09XvmzGTwNQW8t9LIKIWVt2pKdZOJ7CrX06pUm3WAD5r/GicQ/xRl4WGVzAj1M5MzHOS2VhLk4Pvw0d/VHdWROyL6RyIWdQI8jpjyOogLdTJL6oR95BsgfrUx2ItkycMJF4XPM5KUHag8LiDsBwLR/i41ggSgTvls05rsgN1lbAgxMPx6
#pD84v99jBmYZcB1qz2kLhj8beWlJHjCRLbM8qVBzVDcNNRfT0lCF6E7l/0judK4x6lZRb9cpbORCnI59xTGbg7VjzkbiMx3pBzT0LM+gkB5Csd37IA2/19aNbjeOczi59Di5R7MNFJ54X1nxgbOQ2PyGNdZkhi0qrN2mMfWVKBs7UqX2NtKdHQPgx2fGE+33z5iSCm34ud7uM2bmCFmjCZTWGTCUOaWhDxKZg2w/vww2Gk5lvsq2Nf22HtcqSsVMUlbU/4PKX62QZkBmTEPNloGyt4S2QwI6Bvo1lMOiBk7OIEXW7T7AYY9YgwbCc9FeRlyQFnbxZYIUlVLQsguIAH25buSo
#YNDKm1KAkjsh9VZv2SEh/p7+BFoj26Lv1PTM1eT+jIusspMkcZvVpEtJ2TGFpvkpd8BSXMJKt/Dtf8bnyTrHmsYd8lnbNmxSSY+qt/w+gbeuyVmejagvQvH6No+a9kCMxSspuyw9Y698YfjCiQ12nNS0ZS3EC8z8M3kqhgd31GHHixbZY6QAeF3CFr55SXSsKDnTYiqIqFhxfmV9aodUnBGjP8DHB9DT4DwBgxBsz2wBTwizIs3XUPKZescekshF5nATCmJkGexcxnxV4hjKPj5I7eWfW3dpTpz669GFlxlONsS/XfnVUUeFRhqG7IeXM1+pmnCsisK/+xknPS8saGAMA6ol
#UxVu3bV3xdjvV4RFgvz9zjkfFd4fFIWjgTftCrnpnxBsPb+cYM8mh3lvIDR5PYnrnF5ZMmiey9+nlYn1KcU692deOG81+zO/fo2CyVY/agBIU1GvnArqRY8bD9SDuwLuPsZLPSsqg2srOQirHmdyThuyTJH5q1joRRp/tV0xmqzA8fq9g54eYuK/ppJuYKbDhu0Qd/DufYzP4adVtuwPwIMag3z8UQYJ7aFSoxZh2wisTa76ewdF94yTRj0CB5VpzpPKudYj8Fgp0cMX9rakqbqXxXM+r1lCa/Dohof1w5nXp+Nr6kx/TK6l4qF9igHctafaSNGCwcsQBInjWFUOcuXlKDxU
#oqpW3k4C9OV8Hh2y0phgq9S+0KXE5b4BdTK6vOdhOQsijVnk2eNZJNNrM7xNxPkK72qpkyUJK+ytEp2EI0DKkNsB0LDpMgkCYoNkmXKOBJLqGsVZOIy29O9umpXLdCLzwPbYUeFfo5GFa5oUKKUrToeW4DEZzmnQIr3l8dTsfTMai9ey4L7zjN7nM54cw94+vJkDW/ZNUmrR/WRCVCtNncqjNFWi1GMIeU9BoXKTarCSaBJzrcOT6NUIJzuHVyXC7XlbjCOkCxQuynszdHgHE+GwAv+dZ0WS5xsvCXS7RYvfxbNiC7C7Ofqdu6GP7n85R8SKIXtxVNFya55JI3oqGyVU23Uj
#YWG57+Nywlks2nXFNY3C6UGabcv9A2Bd1gkFFBt8KF2q4KZPr9EyGlXWloFri6B1181Hv1a7M6Los+z2232tx87BaTO+to8rDcqhc7YGle05UuIgU60yMs2YtQ71x6b1sOGUVK40P9RMWpKeS7Q6lusO3T257rgflilVe/JKjrzkddKXdRFrNXtnUdDeoInsbSLqc8Fn22ALYEN0Z1V2k6SbbbA1QUNkR+Nt8DhQvYF1kM4ANmwYQptkhzZeaJ25MGE56gxqQ8lKl2j5NWj0cbCUrAAkyNEP2VqEm3BvHlC4uS+PEm5gGhEGXJiQ/kOoujYUIah+9mk9NJPPEwiPkVz6nl9n
#EBSqSDtCvP8D7CLn1QMCyb2mdF9xNPf4IVdnXrv3vCraG+DF0d9Vwut/jsgqXkg9pIDCg4RBOxPnRfod2Hj0HehOwU70gz7yWsf32NqXbY9E1CHRAcshwA3XEOEOoHenUMP6KuYczcRAPv5zNI4++wS/4OUpe7KAmA1CDXwlL7WUBUQOuoNlIcyFD/4JbyNtc9iyhP17Jy5mFG0fl2o/bVGpqvUeij47M4wRm3UJm8Drko7kAoGExHTuaKUWEURIzwKFFP15Cl2Wz/7rW1G5rlL+oEexnGsqEbE5v7bus1HbResE925iMJYKrrZ50+IYWx7BePJ+DMXWrXama0Wx5SArIOkc
#x/SsK/Y8Os0s/QgSR+Oed+r1NerfrqJvENbvnaWfOkHp1Gnj2rA9E/LOanT16AbLZi+jnjeSnOBV5nfljD+ux6d7pPLZzHzj4Y/0/XemoH26X21SDX7tOtseXVH8cZHNMFRFHppjlHivoB40D4+a51at7u7mOTgmCfmK9Ljhpe67KfnGYFTbktUfjd/aSby53mNyvPnjLBN0SG8f+01x11auZCpCZr4+VgFa9I6T6LhBoN41lh6YArgHXvai488OSBR9b+A5VkQbZi7brMwjortzvWnIu0sO6VW65tDPYg/VeGjG5abQ/+hhG8h8ywQvw3hPR5CAy5V6ZpoIvXo9OX4/PpuO
#T08MrTfQnAiQfvqR7rnKJ7yz1KPS1w9JI84DVtLBhXpfMSVxneMN5lVVzrOcD2T9ktACvKyAU/MeDc0hEJU53mHd8FpWRsSCWPE0mwMPOFEvixS6Chq1+6lbhR5P5K8cpu8ZeDoixRaBZgp6oNWnKJtztVP17bbr8eSgQd/ZkBuvzOWnu8KHa92HQRkutYo41JU7/SQKfgwOHvSR59OnY3GyzvPT6rdFVvPJKkmxXfORDaIHAm17o/2z7mdJcK2z5NjS85/JC08w/jxOcOeQKRuPsjRF0zn+x9eTpqak5zuKitoZ8a5Ode+pPZ/AN1ee4f47q87wEVdcQyp36s1cItz5Vgzr
#7NaWZN9lVVVWKnE00oT+gxcYJXr4yGWZ19mKiVLmDYrMEI8QFE+ioQLA/pMtyhteqWvnkXAzBTTTDEvp7n16ZeOUQ3vmmfA3ekborxXWcfEH85dM1EMw99qF8yAaPiwYKWRPsW5Sfy6Fo+fvEu8M6e+iYv2igkkbp0S+O5UFhqwcAI+Bh2J4WEm6TCBhaQ6ZMHKZ2GOtLYvaJwONxG5qahzOwUfG0ti4BLTkWROAqLJ2edkZU2wT3t9N6GIvdvnFKfLkDjn65MtqLRZOU/geah+aMlz0rEm8Rkgopcuqd6k613UKMGKr1RMJ6623fzgHlmBsUvKc+hnFZP2OzLJjY0DUkHU4
#C2iOFICt3wOIsSB0QTEeJwRRmuOl7oKKaldEdytjW6xWaTsuPtkBfNn5P1BLAwQUAAAACAAAAJxddcH04vsKAABiJAAAJwAAAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctTG9jYWxpemF0aW9uLnBzMb1ZbW/bOBL+nl9BNAYcYy013cOih+zmUMdN2lybJrCdFkUQLGiJtriRRR1JxfF1899vhqQkypadtHt3+RDb4sxw3uch9dv+HoG/cPz10+XV+HxsfuHflciLlGqmSLzK6IJHJKXZvKBzRiRTopARLM2EJJQseRaLJaFZTLgGeqZplLCYLFhWqHDPbvD2dDwcnV9Nzi8/
#VXt8YCxXRLMHTaaiAHYt2nbhGVGrLIJ9dEJ0wgiNNL9nFWkfKKK0iHk2r0SbvY1KORiCuyRUk0IxolhOJRhWb1CqeDUYDS5OJ6cj8sVYVAmbwJ7OyGUiFGtTkkpGijwGwXGf0FRkc6svemRdmXBv/x97syIDM0RGrg1XYPf86CSPKsHfjBqo8+LgZrxSmi1CS6vc523HfvasHftG3zUfkbkAWSlVuk+UAK1A9TyluAF69DSbp1wlZEbTdEqjOxMU0BPldcx3ckzefHs0DyDqDCJMDjqVdAhRR0WS5/oILQjPnJx+43HPGdMUwjItV0ZCKS4cJlIsWHg1vpz+wSIdXkmRM6k5
#UyDCKXTzovTV7x0nJPxEF6z34hZ0vVFaQj7cuoXPNC0Yseo/Oi9d2cTAsEQiM1loAxXRjCQUnEc3k4WkQtwVOdGSsdI9VM6ZddCBiwSYbb+EZ/CBWh10LyjPLkB+t9e2egUbgBCjUzvFZMnonWrS9cif5EvCJAuso9A5WZGmJMgY6fxO1uNlVTW+dlq3hwQK3sbUpsEHtnKON0xhlZw3hhL97WLifvuOHjMdjIs8F1J/5NndOfiaBOb/po0fxIzjUre397i399u23jRiupCZzVxlRUPXUZpn1FQUtiWvT3AIrpzRqK6GZgG+a2p4LVPnFAUVbPzhp3aZdUMRM9973eIuuB50
#wU3SqEe6ida5Onr5UrI4kkKpUMh5WNCXsQA92cuuc5BhlkUwun4OM8va+GM2o0WqW/jvRDDjYSQWLyXNEy5Zt4rOLhePE+gvxonXdxIyl0NNzFI6N76tH2HxjAql4HufOK9HkEUavpeRSRiF/wKW5JIrttltMeKNXltyphCNLvR/TJYJ5NdJKrClLBOWkRwLITO5rKv23IxrW+bt6qZD6AJSpCqs9rrtIJPrq3yGlWGqi/2L2JXa4Y81zbZsIQEo69KkX4bcT6F98lbSpbHH+DqGcEU6XbmOTVP4lCyLmVQEbHF6mzkjCm152EL8wUsPhpXoTgySoSFia1wz+4LFnIZv7fo7
#KYr89ugoY8uDXktnwLaam97w5qBaxr8338hQpBD2Y9LdPzz85fXJ6+6v5Cv8PPTydIPy7Ozt68NDR/nKo+z5jjEWTGUBE2qb/ie4ChG8hznBZGlB6J6cwTwZm4lQmhAaHXrNLdDdELCUbd1mVFK8YzChYLS4ndapkc4tHeIQtHt+7ZO/9cmr3tq2LjYw9ngaQ4DDQRxvSLT7l9u6cLktrG/6tvn3PTu8nWrXmtQ1SY4h6K49/8JjjW5+9fe1hfeMzxNkefXz2soJTPq5NAjuifQyUSqVdmb3vGHBUkBX39o1LUf6TZRQeXv4cHryy7oiwxR6jZn1G+47g4pnSyHvTlMGYx6D
#Yyx10GLV+0uirG9+QFZLzzk6qv3ZlLi7ZY/YDHpigjBPRDTl/wYIblANtAr2wHE8zskCGneJZTUiCoN9jAY7gLqFqMpxGKHY+WkEGEDxKU+5XsFwnUL41odvBRGXkNzMtm1570P1SrdSEyNbsZSZNv48eO7bhXJwPoFIVESyOWwAICmujjLrlrfAcYRrdh8DvMo+/v1wvO6dEcidC4d13ZAYumf1nLA6+d2vYzwLFYBAZSJpplKLcwIAZqQSG5ayzmMSnHGWxqT7ETm7JBhbX5KuowEk7dV9JeE9ozBcyoKz+7aSpflJoTXWphDphOfblHOotdQMGZFD8xyUOhNyQfVAzhUi
#Z7OZ3wta4Khz2jV3brqgeQ5hrhBqrevCrqAV25gcWPXss+vIs45MDWld1jjmg0zoigeBAH7lWXXMMCK19aTxDXrCqWAcHDhFKmUb4suH4WQF8xYRRxdbQt5dn4v7LmMBIbCFPclkWvXJHRyuUbp5zGN4iEWKpTU2pcXic0ASDwTyPoHkY3HYEItlfNDhOL9/JfAZALo05oSXuS3LITQojWs//bSuk+/O8BwUAGfzW9PsELMdNyXhWoO9duDjRnRCQHXtrXRQaLEwued9rU+O0FcxlGVH7TsdPtZpV7m+TISAq41xVjXsYcKiuxPxcGtORqV26yYa8Z4ZdsBtJtiLzjdMscff
#DcOJkFCHL3oWEVT12Cpxn9gnU8OjiErwKkInoLu2pVZj5+oKhUvIlMVUTMVD2Gp7Vdg7fVAPrYYTHG9T71KgfzZ0vfYMDgyFZMaOj+Z8/d2DDoqlnktmyOjS/GdNNuTHiyueQum0zbV+m+Rtw64Svz70zD67Rtsgz9UVzby2i9Mtxyfrc60h6rnDDOQ/a5RVITbK3HYqvTamGqqBvbmiqGCs3xVMbiEp5BM2zueVVVtLzSVfULmC7c5je+cCYkPzU/VuDr1+7p5jfW0dng1p5dQ8g/mYxekKOf3hiSZ2N+S/ZXbCIMl3beMxPr0L6jIxdeSKynu+S6U2Hm/5adZqwD/J/d/r
#zJ5t7YjA1aGHCf6pUCQ+NRkEjY01EYFleRKwwLZWjJ2S29CKk+bava/kPhmQWYH9DNRTmqYpiwORwSleizkeLReF0gRrALJbFQu8ZgRkRVMxLy8zBGRHfVVltHdWgmqpAIwWYxyACcOCZ76d/RJoU+4ueqNCSpxPFSzXAhpb6/ngWQeCxL9es7idSggRuKdI9Q+cBgp44HVIe87AThdBe0hJLhQ3ifScQwH0Ss3dgGgcfPAaxcyQJ7rlj6N+TGHbDtvgJGbZuLTRUHV7NdvYmnpMkD64ohgw++wzZ0twT+AOnt4uFfflbIaVcVx1XCfODOj6Z/gZaw+mp6N/LJFJeVvTsRG7
#oHgDety42DLKY5TNokWRATjpkAQYrZ1kiCJb15kDlI2a3UJ5s2OLW1eKPr7Y9mrFLZTx8Vm2Hf+exeIP2aCai360rIsx14cIw1pz5BpWqyQxZGWSVHwOWx/60Lq9rb0XCza0tY9yvwAOdNOt0deQGdfrzuuMayjjT7xgU03fsOAS732RJnMDDGZ7i7FtZHDU2b7vE/7yZ2vDEL/yxhpwp2oPEWmj3F3Ilgi1hqcjthD3NB1HMNScV9qYN8ha2Etk8KQAR9giYrfnthNvhGA9wDYhgZPHJt0uADhj2m9LaAzv53VqFyHTYzZEGfDid4UJU7qZVutV+f9IylZD2jzxF5PhT3JZ
#6OATzvjNxlYl7hhfl2zJY1wbSCmWBghvbtxYR/OqB7uzpo2swW7R7g5GQ+CCvw/HOllkMKehk5uT0pwifjLoQbt+xuLylrF85wEOK89DGN+uIvcwI+t3H9XtDzoMKKu+jMdSWVjojO+fd70GfePqHCcNpkDf3WvVTzbfVrTfIIUjyhU7vYc2vPsqeGjvZAwl9uYtrxmaJ3E4NR0drXP3t5+1ruH3wJQIQnCRbb4ucLibZwBjV4ggdrhzRhFBNNCDHfrH5IZKSfFViXlwOdsCJZjqN3CH1xZ8eQZrPAsnwGCEQ0k58EdsxmAARjtu4d2X1jt4iLqV/p7PkxTv+80rpK532+/p
#/j/deGD22dh+B/A6boTEi+0TMNF+TEQTLh7USLPn5LznMQtOiukUYH1wvljgWx/N4FzyH1BLAwQUAAAACAAAAJxdTHuGbWMCAAAQCQAAJQAAAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctTmF2aWdhdGlvbi5wczG1Vc9v2jAUvvNXPAmkgAQRSW6TOBSmrRyGptK1h4qDIa/UmmNnthPaTf3f58QhJJRk2bTmgI3zve9975fThy+E8nvKQ3GYrEhK90RTwd1Yeb0+3NOfRIbAy3N4QhajVB9Ak231fJtoLbgCwkOIpdhLVAoMK90RLaRye73HhO9y6Lc4JBorzuaF7a8emCcm
#kkTDfJs9D+sXpTFyrURVrJuBXceNuIXgWgqm3FuyLfabwWmf2416+TLYJVIi10se4jPMoAJz18hwpzHM31m0FpowA1Fn0KVxn/lNuC54Y4kpFYmaa55hrTT3k1lWJMKh8/X03hlZE47Pugm+su+co+wnEeFR89QeiRRlSvFQhnISOwHP2vVhdV43SKmiW8qofskh9BGG9axM8EfF4aioVVWye1dyGMfOQjBGYoWhc0JW8tGOfs1/kSlsUFKL87+ryf8xPNfyZzc1w79zUpTGDselESoAppb2EM0QTmfXpiRj8GZXcQw3GImUsDH4s9sDku9qDMHsI8ZMvEQmfbBGrSnfq2Nz
#WhfLowevoUfPYc7IyKj4a6Dzu9H5OZ3V28AUdGMKcqbGeLfCdHpkWv+zpOFFxnkVcZyyPlzTEMFaV2+87DI0yTf31R5bhmZa686aiK4z0JWgtaPKRoKdYKadYEuMqyyKQnJ2oxcmZUrBg2Gl0iNziWjbfyY6rynqPYJXi/ptq5msM1Ypwg0qkUjT0w9lXa/M1yLFRSbW2bRk5J/Il5xcoH8Tvg9D25n1yP2WyP32yP33jLwLecfIAxhemKR6GoKWNATtaQjeMw1dyC+n4bX3G1BLAwQUAAAACAAAAJxdiG33OlIfAACcgwAAKAAAAFNjcmlwdHMvR1VJL01haW5XaW5kb3ct
#VHdlYWtzQnVpbGRlci5wczHVPf1T20iWv+ev6AqusX2xHWC27mrDZW4IIRNuQ6ACbOqOZXOy3WAtsuSVZIhnlv/93kd/Si1hINm5oyoBW92v+71+3/26tSEOozj9HKfT7HZ4eiuj6+LNMk6mMh8tiq1nG+LtKo3m8USU9EycHYhJlhZlvpyUcZaKyzybi3cyKpe5LEZ/K7J0wE1FUUalFPMoja7kXKblQBQykdxrksgoH4goncKXUT6ZvZzFV7ME/pWjZ8/+feOZgJ/RyX99PDo+OTihT/jzSRZZciMLkWSTKIl/lVORRGOZFDBmliVlvCgYaLbAYQpxmeUiUvOBaZd5lgB8
#Av52/2Tv08Hx6cHRRwP/OM9u4inARxTjooRZi1J+LQkOkCiGp8soEZcKXxrrKs+Wi0JMl3mcXulRxCSHNjAHAxubJlF6tQRyiMkM/gJ6qbkc737aPdw/3f8Ei7FYABjTa9cAnPMTcRuXM3G6WkiCKOGTzPUCHADmufgFJwR/4vM/R8kSxuHvxA19MsARNCy+7R2YkF5a0+l0JjX+Yiov4zRmUl/LFSzHeGWhjcRbeRktk7KA1RGdYpLHi/KV4RU11NHZ6fHZqV3j45O9ZVFm86Px34BZRuIDLvBAnML6nsYLXt4jXt6BGMurOE0NWYAW4mMm9oi6iglGzzZ+ena5TJnxfpEl
#c/kek/UUV/c3GnwR5dG8Z+ZxPouKWRmNE3nRUasyCD7UCInXNRypfZ8R7WiefC1+7vVoHnmUFglxiRj+Sa5El+WPsfuYMRrdfp/6x5eipycyovUfyr+LLnFft69woIFIJGCY4BgGhOaS4btYJlPRJTp3xfBEiWj3LKYmRddCVkL2YNhq8e6Brgn0AilkYDEHi3+Id1m+H01mQ2YMB2H8wfkQQGruzUxPJjA7IzWdLyMrBOebFwb2HRP/jv4HRSNdQmsxgIXXK35uRjHwLh66MnZajWujhwuuDXGKmtvobVwgm36eyXR3sUhikFHkmw4ocNkPELGJKXcTUGjTlYJxyoPZ4e/M
#X0ykB6MYYBGDpANdMQkCe+2LhANyHpWTmej+VeGO0uHLln7gANZTvw/mfhoGqb4PQKy2RBKuAjgR44fJZpBWzEi/cglzS8W5rzAvfv6NVSZyJfHbjtad+I3ikh2tQvE7Pfzds7tW2ztGv8C1vZr/USUvwYFgYwwNsmuQ7DZD+ycpwWTq/uBggIQvCwAJ1miitPeNzG9ieVvgd8UqnVgVHwGD3EhjTZ9gtMAulYra0jdXOA6bS5FdBoyXa1TOFlPor9UJUf8D0cCzLOcZLdD5hWcyQNNVYbPG62u74T92oUPv3+68RmewCq0NwZGRoEStgkDqmvl4ZqRx3HOjXKyOa1RqtaYP
#UmqtaH2jeSDwe+bSLhlvWC6QY+boTt2SM90Fl9B1nbUjVwRc5joHs0Pu8a8DW9zOMlAsE+C6qyxfAehkOQd2zuVEomTgVK5kKnNoMDUDB0f5s8wL103FkXjwQpDAi3Q5H4OLSeKJfjAC1yMP4wnGAFGSjKPJtR7g49HpviXPAQobaYxC8HoOi0m2sBMj/WFwUX6u0gfgT+J4TMGzA1/uPsrboQpPXJ+uaHDoTlbg0c9HCjv1+6LDvx3fLk5L+tYljRZG7fn/J6wa8NrBfJHl5RA/vYsTcMku4f/jCPRUVarfqQfPjDM3TLPSB+iKXznLYZ2fn5FZQYWUZNHU5xqBg41oxX7B
#sCxKESISNU6XktRltixDem/03DUkG2KP+EfHA4A2IwtstYkGgik0ege/PoKq7nW5/eZxlILU9E3jrZbGW9XG2y2Nt6uNibtJWeKcBjwa/9rug28I7k0ujWcI7pwYplJ00mWSOFhi0CmAV428IDtfQpuVEdUFDuwHb1ZlQjdSl6q7u1zkNsD36Bfg79HeDGQnl+mIRu31lb2/85X6Wax49lBzfV2n7ynJ2IvyKTRrafFBGUQjB0ixvteUHZG9bL4AI3qYTcl5RTKFWsGAxSHY4ek70Fh7vGQIkNoqdRhWifizh0RUMXIOcRoIXw6f2Ekg6Z+PMzHOvgoK0iczObnGT07MrhRK
#RWsdR0DX0hsLZYCXrpxFpdaDRVgRhqGSCcBwsAZ4GheLJFoRItESPC22K+zsaI3YMt89RBTZuwYZHR/WcyDgmkYPmfQBKLSiBja6ieKE9QbpTeXg7cDHzKRGFnk2XU6kQ3l3iGpUjj8V/am5TP/BmsiZuF5QoJBZ6xHL4k8sWa4i/8BsQcTqdRa0xgPlwuKykLQrQsLfMWLuSuCGOLgUWQqyvC3ooejZVMALeKITAv0BktzluDgFxKKpL8wEA3BbpiVFTNvVaKlj+r8mBJT2aaQStn6TfQ3DoHaYbnrtoNzQFCmA7SZBvrLtTmRJrmSvavl2DRM7fx7nYJPzMpbFxatXCFV9
#sXIXod8w1EFB6MGqw7zAHSga51SuEulofszoLfMJBM7PlW3bU02p5fMLHw6zhVWuu9NpzwBHQ3C0LIcfUZ15/TYgenGEyyyciSiMy0YSSe6JB6AEx8Rfffyp0hWpdoJ9gYJAfPPRTnHQ2ucXrw+36Pdrw1raMU5kOT3hMBTx+vqh6YQC2jpSG4L4a465WDCWFPWLsTTqSU4HIr5KwShWgHsfVXBqZvIs0G5DHGHy8jYupJZIxEHbgPkSI9VEi23h9Pucgx1k/Qv2OBJvsnwKa4u9OJ0sTDrZTaZ2knGimq4lstw20L2FjTms4WbUqnsRAKBE+Lldtf/54nR8HhpTi70H5JnX
#cj20UJDfQBR/7fWlr8Pqhx7fh3IdWfy2EVEfRYuc7vQsRAKSe0UD+zyoFEynsFaoaATmpTHzxlpaoa4R1tcGZm5PVgdhVeBxyMAhYN8RQ/1XSA88Qgc4cs1rvaZVxKauVeTOLTZONfiuxs26/OgFkM+v/Q01PjpeD8MQe+w4vV2LHzvPRuTTKcumG7tM7GYONS1wX01OD9KpRG9k8x7ZoF5ryYX10b+7UNBQ30kgPNtIyP9TBMEYQRzSDf/ujZ12yxL4D4MncZurjT+d4IdQobKlSZFJXBaeGmuKRahHLWTw4XH8RIPiMx44DFDtBAQDJ5sppk1UFUc5WZ02wCez7PZIZ+qn
#HmzOtReGIjpAkzcyFbcz+K+soRQX2IxghWOQk+rOICfNkXno88AkzzkaOS9AJCazi44/US+FCo3J0D7aLmsAxjiXAXL7rT5rfnktuvh3N9DuMPr6OZ6CQL8Wf9jedNUJR3LuhoHq4wdHzTjjT1WGLYYM9wQz+xOlAnxQHrlxiyogqKyxjSNXSyI97xgopD76nmvV9zFxYJF2dz6HyOCncR6UA5lHC0p/GKHQrEkJjzRQXxAWDBUn1aStnudDVaFkYyQOQD8c57KQpU4XHUxhPtChKEF/0dYLq/y6htC1B0XG+ZWMig5MynZBYAvMQIKShEZc6EHgWlFpyORYwE9L6VhEm4eI
#pzCD+DIGfIJ00LiHlQaYU73t4+oOs7syEDaTMTGz8XTE3Ijrz79xXQcIrure3XEqO14HNjF2HBzJXTKfdgKLTQlUDaP+OJRGveu7gleyFgoWUQxVCtNipClTmIlDk5qyUZ5eT8f/X37bvPtCTtNzMbwM4NwXw1wCT0+k6J7/NRr+ujv8783hH79cdAei263BV7rXTS+JIS+KXhwxND4g4zjiHdSh8Rv82Q45v8RNjyrRKWkVeqLVxxClv/IVZqcDmPl6tMEk4bwYNYPj0LEL1aEaDKmzrE3J6HMXa9xa00v7IB34ibwgFlzDEbfxdSzOPn3wK7QUM7ZLc7Msk0cKU74Bz55z
#qhEPFKWTWZavmd88KbGQa+SDhqkOhEr1GiQWWMqltLecL8qVg0FIW6DcfIb5nOXJuyzX+PSM1FY3FHiHyHmqPcrurCwXxauXL6/AK1+OR8CnLz9Fi1mcy5dgDbe23spxkkXlS8T+pVtH4Sx6srxyVQYwzIfsVuYH6U2Ux1Fa9vr1xvTbit8PFZFraEZSCiL6l2JYFdKGHn8psN2wW/Olnz8K8w2C//zRbCu/grdP1X2+ZcLMdsMuRypvMefczsqgaZu52drxAUdfpHtwnAPadKWSRBgtBYcB02c93oBeYCXeAKftgUZ6DJM4vRZIij7BcWyH2cbQ1RBTMYNgB60iqI9UV0TA
#OOuKUc35O4GQ5po29nzZ6lK5JYXCRNVm2TnK2Z9yd8Ss9AAxPcOqvzepBNtuVMkoaDpMaFPXa4nf1VvqCptwrYHb36FxY+GDahNjuYFvR8JbgETTKE4LGK3n4dl3lERD53Ovw4WfkGX6KvadQAedWn0h7PLxRtiUFCxwB+jaolRbqo6rEOVXsuQUDm+2/kOc4F658i5+/m3/K/qNuMMOrdDZcPZMadflbkfsFhMJbjG5RxQPiLtBoKsaYkQJkKPLXudLv6E3zoKcUz0PWJQcpr/laMbxE1LE43vzw+5yNKSJFZDTiII4VeGg+zks0mEttNZE7fI5yje6JNfLF5UW7+pLt18Z
#XCfqnuvpkftG47D7hmM4M2al8im7ffysDYjREYgMCELJfNB9DyL0K0pG0nV5Gnx0x933xDlmgX9UbI5VE+RpiPenhx8ERhHgAIBITGZRHk0wg9aTo6vRQPyw8XX/37b3d8TwJyxdwwDPtKlEo54m0jWH0L93DmuwO3wXDS8vXvR3urW9yJn8SulQwOZczQvC69PsIC1/3O51CBJw39bFQGz9q58yo4FtuQs4w6XY3t7c3FSOqwGNu6CbgMof/1AdvjoFbPXjH7wm/uYTUV4nNc6RGhemf8hDpeZrCNV74g2knitPlmP8PChCDadBVZdH5224u8naeGaj1mptvMxA6yDH3zei
#lywOnsD8BoBGsdv7j3438Hgt3JLFB3BMEJJWhT6kN+WaE32zLEtXvlVnN9WuZ1ZvZLM9bXXQ7qx1FTQYkSwHEdvNrwqqUXKXux8YiRR7LxwOQHSn//JNex3OA4jLlKlZGg0JOObLXhJPrnt1weYyus6YIAxER9Z3pEmFcANEDp0Q0Nxg7I/zDKYDobJ9WNEEd/11WJlm6fGy6XRfDdQLSqyE0yS+g7Yj3mupV1PBb2BomrtmHmTGu6oNDsoeINIgfuPKdubCt3DsO1Vgjlt2M9d09WojaU/RfmuK5d5KsE7zODV+eowBL+aMQI56VMKaQLDDgY8uYtQFe6bHsepga9bcwwlU
#9DjSJ0Fco2I34K5o962pA4O7MovIG3TV4c+dFheOL6hzuf6Il/URnfpohcC9I142jKjIqxxtdLELnXFkt5PCPk5D+tWeNkrgCKlD7eXUfu8l+HjmzsNqeq8W1djp+wHGl5HVP3d9jQFVPUOk4BRU/2Ry0HwEgKLKG+VWXMYJcBQ644AZn5ljNGxuMFyn3rocFgkLBonvVYR3Ll3eduo5rRqgQWoEfWo82aJsvKgLA624ULkEPCb4a5ysRMZscUkBCugBmhzVttUjAK7h9JzThHLw6nSiK6Uq2McB1XQoXZCKAuIz3Jtb5DGgX64CGFHi06kC5cHQxY7SlR6sBt93cu+VfhqS
#YNV3tCvagY41tmmIsK2ifiNrcjEd6xlblGo7gxcvdmxd9V0NZIU8YHHqh3JqnfCH0v3m57U+zRds+zYqI7ctTy/Y9Fitn25KKFMtNCHKyOtGFlXzFSgqdXCJauFfvTqMlGtfxx1/IA67itMo0avlUK7WPkA9l84NMcNdldtCh3Gb2U5zR52dwudh7tU2+OMds7uHldzxK8zkwQS5xYI5ozQdscVajAX4o+M4wSVaFqhKPQtRmx3lj3unsij1VszJcoEHFuT0KGX9rR/Yw4xDfuBEhH0xBMr2Qkdo8ASq2lnAYvIcPEyY8nj1UZa3WX4NU+xyFKly2cpP8dqaOfX7wbiyiXYV
#VqnQ8eQaXHkggkYLvNgST3JFoi43nTjl89HB4tX1dZbPUPd4LrbhTcTHCvRZV+NlwAPnWCpv+6BVDm8deWigv7Ejxjluq9xhLoxrmrkBNjaPWqL0ap+12fhRCrGmDPUmaK1lTRVeBrbE8eceRWi3Qh1VWP3yIcqwpghdgrWlQ3zChtXeScU6s2OgTDd8n6nBUTdKLqHlfUraPChAFb1Ms4BtL0j4tGWvLJ2ftB3qsjlD2YGPs19IltL+AYHnqQTUrimwc6YR1LTYsPXcu0HoSgsBdUFmqbXZEO/IHdVHPIF8+tCbVr2+ugXNAXSOc/DDLsENSyf2+GsRUFkEXE7V2XVyy9nE
#mtPsDb64ByZKkj01C47zUaqDTR0zFlPo4B1oD1HJo631nX3PH4AFdbKPrMPo7H3H04vWLg+3TSGrdN/EwiSs6/fQD2nH1lZhT6j5Sfhbf351Z6mealGWjapgiM8x8ZxLCBeAqni2TXF0RK7MxOKuCjjBPapwethD9lnYOQeziVqySfHzDPGyAT6Ks8XTAanB06vFQIUxIuJ91SV+SFboyZjqJUBmUiarB85qq4kbjGql+pcKgPPNC0dM6qjocb2jmmSKQbk6n1vIEwIZnmiRJfJd7Nb5qLsoGqfVKLcKVKuIWLwohiTbp6PJps1Wm5vEkNmLn5vloaFGSgwvpe96kvJQU79w
#a3RSqsWxQbUTYD9A1oJ+Izeva/BgVRbbnB1zwY6OdPSNIjvCKPwKozXXaYUCom9ZZmWA2lomwIQmjFt1VA/VpZ06D5Wg+H1XdvFODTRVaxEnrFOspf9sLdVycVuvZMujUZN0rVO2RXg1Fm2tEzW3FW0p7GslW2Fw5tqTioul/e+mLMp3ZYf7tYbx7h6jKtzUAv+v0ppH6toRXWOKruCyUHWn6ESrG8fQhJnrvMApBPmbcV62+TaQuqT6GYbWWyYwIT8peR6TZU4IF7QPpm5aAxdVwuRXTnVs/ZQAGNeMUs626jbz6117vLl2QjBfqq02cu77A3OnAN3RQtduYW2urgwShZSt
#176opGRh6/OHPPdFno0lF/piueLQ3kmHyFEAAY+SaJlOZgOFCK1KXFpxBgrS7S10NrukAuUkKV7h92VGmedIlWgBkfC+ClgSfWkCHxM22NB8HMDomKqr5fIlXzgWlyK6ois5siV4psAA8lfpnJAZqZM0MJbjkkXJbbTCizqc48YEZgQWAry3T1iUq+7hO83cpeBim1sagVcRiELUW+v2EHVxCJdv36bVOmr/ipLg9TZ7zHQ0N3dij7hsg5r1q1dhNGk0p6bpLtzF3Z8xLb3dhSdc2OGPWLmvozocGQh/K+Pb7ngFkuTkN5lrzUjpX4XVm1tTdsylUbycuJDHyPOhG4AqTT4p
#MXsNzEo1+cNKA0oTwK/2kWrDhJt591MoNBRDunbBYUjwzpXqUNymroDDVbHrM/RwaUe1/V6sZYrbK3QpVYZhz0Q2qLeaJhMzMCJY5FnM8CCZUq4G8ixLqHhtuajtA6l8hFY1LSr3sz4OxXO4d/khPozGtGeLdc3qxJudo1tWqjDOkQDxfC6nMYBJViPnWDfFm7mqpEXNg9QpMmfudGiEkSL9aqHT0RWqW8pFGc/hfxpJXwCWOUe9GDcMdhOwksVInIGrn1BmbCDmGVbHxuliieMb+NhvjEUtsCLga+INpbxNhmr4Wq7GGe3KUTf5dSIXxtzCQxVf08k/oApgBMph5rpZjFZE
#F3Iq61K5BmosUeZVWon5BIh1nYJ2HokDGpeIp46l/G1ZWNawfd1VABuSZIU+tsf0par1kzJbOFL6OYrLAc5wgo6MBfLQa6jq7d8wQfcVPU1H/QXbH6abtzC3M9TGtzAxOmtThbs78e5SJYOW5dd0bcrSETpmBFesfFN2kN5k13K4ewnuQVXRhO3YMX7GWojeITBHVOKWv81urX2nVKXd2YGiCN4GVyEab68O1p4CCzSx8kXHIZSyr4G1t8aA8m8VQuwpMVpPjbsG4wfRqSwUi76ruzta5hBLa/SUBJLpq9AjfCpCdWjItkDQrrqj/VBtd8RB8T4uEec/x4VOCKqHo9ozp/yw
#sY2XUNS1ER3WVq9rq346Q42ADP7WqLZTbHvx6lUqb/VVTdR9dIC1/bg1BHCw0QkEN9AOr2I6jJMEtCvgPS16P25WLgr015ocEWsNWOfamjHzhBeOnlTW8I1ZML121p9f5gWoF6cEjb+xgkqUEHyCcq4KpdXlVV6PALVIBarHeGx/d7GgojLUsr5Tpm5WhDafdHZ+/+9LWJdemCZ/kqv3IEmJzJWcCnOY3HV/1ASxNu44lxgUQse3oJ4rRXKqQI5r7+oFcq7TVVkbTjPIEdYXYn4hTAJ4ikdl6REF2nLE05/ayiLr77mndtZBvsILdy4PE+6nfllg55a5Kgw9IKnYvubC15so
#pEHGlHDVTsMFFJn73NE1lsu8cb6Fuqv7/PfN7QeFnyNWd56kE1eD8Ld5mfvplC4DQNprP3K8arVnOla3AWuh7LzvaCkPo1CWGFlS5RgKPDPnms8AmmqR1uCKFo5o11/O/XREyFNFtWyhNKZjRlKMt9GIUEulujyppiaj/RaNzi2qT1zV5fKr0V/8rVKA7Tfpcg4GqTylrA5G8l4qJ21P5XyPiL8KUcdMHkwdiAbuMLUXwKtAtA7Si6k0WE7KRolJ3xDohtByAMq2wPvyMnMkzZTHYOFMOHPRGCg+7Z5Q5w54TSznqbJJnRrS/VoZonO0OE6b8yBoCColieaIc+0SBBdqv64K
#9eMG/8nZ/1jzdHDl4Jo5mAwhTON1EPpKvAtlCPVR+/tT0J1I3WUe3NGla2jcNufjLEsuvN1mcxm6rWYy4zsFTn6WwP3UF3f6yphwMQfmteuvBDivj1K5425av7H9tQeUiWW/aL3j3YONSfVDSdf5Dsm3UPUHdrn4KS3Ax6w01ySJIXFn15GerhhyGYyhM56CmHzjAeuo2XEDhKpMwb+V/gGMqe5sambMcPmJKmWcekYrJBe8N6XvlOfduN7oRZ8G7nSd8tMp7+Ho41vVwiG+Cj1cJmsrXZGTCRGd/vK3i1Wb4HaxliVvHNzhUelgmvuu85STbV5qUicmW6SpSZjuvgf/0kQd
#/nVnH2Iguv7bGJXmFP3TzAnpqM6HLJo6MJ+QKf+/a2WeYiqCtWEVooX4eAO3Ze3Nn8p5UBtpyUpoJcYOGPkgeq+oBsuxLJWKQu2fHZ+o19fYi+fOPeWJeOgl151cVjJFh2zeQhvAYTux5lwCelUpu8qk6g3rM9FtvVtgo/tb8z1e2JrDM2tJSFnVEayXQz1ZI6jb6dc3aaEXfAS4jS8bd2+bXZNu4QK1INXC9YDfiSTMh60EebK5faJw69tjnybc8fTrowSbrQoLNr1CwJdrti9GrjfDJTCqR+VCR5zTd1vnijVE9B/P9mQccQF4t4qqe+093IG7jJtQ3vwn4bu5Dkv7DoAb
#VRaA8AJfFncj99Q9F947X1qNv8kXE6Rfci7+q70T4dQ8dt6I8Du/mKHikDgYYGmkNv4wS+/jlv9xO7iz7wAb8ahvnTdXqErLpBQ/hnuzzGL4c8/LDMjJXuuFByZDtSzk6W22Z95HYVLEdKsDX6mIU9va3ty0M2p89QLN0oNZQ6n1vQ1eV2eHvwrSunJtpMViWH0rZJVvsccHmV6VM7VVsVW/qRXbnAEslD/MV5eRc7tF+8hbv9vI2w8YedMBitw7oswgnw94LVBCkmhRgCflnoJAdsJt8Hw6nKi3rNCZX9qypA1smapzsRNeXTGH5R05Q2H704wA6VegbJvD4Q1vPwmYW7Pn
#6AaRawmAO4UqDarvOXHoTqfY9xpe3hK6bHnCO+4eyrUQ214s5A/wj5rB+G7XDXkDr3XpUH1u4UuIAphW724G0gQvQrBrGth0/V3k/veR+W8n7w8aNaAQ1MZBt37snNm893PVNgRs1GOku1/dMifBc/mdkz+Km+ovNvFaf5JzmNJanOe4/cnWg8bbetR4FRXULCBBY9r0eiPX1yOtpnYh9NuLH+Hi/b9K3TwxI7NuWLtGSPvNA8o1wo2Qx+9wwXv9YpHHOPq/v9+uGz/thWpV9iS/puHNaCHzTq0cFyYQ9VPj1kXmy/N0ih7bqwt1WnvZG+VqzBEUOuOPMPDGST9BgDAoCsLC
#nzWBVYjh3H4OAUl8DdHvv7i3oHdbj4aZ/m+AVpi9T6cBe3mIBZ+jN/mymNFrNejGrEX9Rm9fsJq/CQbdjZvoRL0CPWi6izziVwyYE/J0WoNfBVTSdf1Uc8hXuBayrWD2IBWny/w6LmYDfjUMXopLvbDotnvQpRJZMc3KBG+2ikfiM72RnftQXom2swtZYqlSga8up4t1zQg4Ya7fnGaywMpRrFacYoKiKKMrUCddPq3Zjc0XfPYgSvGSIDrkTcFCHuPGu4ZiRQ6h6QndUq2BOv2JpccwL5mPBKoI84YHpB0wunqb/G20QiRlmi2vZk3vaVfc8CbLQDmmI9QY1NnAa1oLf4ue
#9mRP6Omh8wIOpVULuov5oqNfuaA+cnt+Zws11xdZnfIhKqJ3r+84HraHfdz3BI/7GmfedrBeIN8MvWcoD0x/xMtxQBWte8AkAPRKgjl5CO+mK/WOK76gYppniyleutvMzXz7R5V26y4VhyUUfBJDREXpvB9PqN3GwDppu6rpWlsxUTOEdZvc0X+1LWjgggDdbVS7I4DaqIsIzUG29TwEhHXBl2c47+QBHuG1xtyP2Ynh43HOE89rqjGynZWLnnM/r1O5d+dxMftKd8/+F1BLAwQUAAAACAAAAJxdMx45MbIGAABgGQAAJwAAAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctV2lu
#ZG93Q2hyb21lLnBzMb0Y227bNvQ9X0FgBmqvlupmXVEUyEMcN02AujVit4lX+IGWGJuLLGokFSUb8u87vEiiLnbrJq0RRBJ57nfyNzTGNL6kccgyzzxO1pxtiJ+Ilwe/IbOEBP2Xxqs+Gk3OPZxhTlDAGA9pjKV6jW8JF5TFfYTjEH0+hwfdYAkrwj8AKicaQiIRcEJiL6F3JHIoCCQZupycopDc0oB4wJMkBP7FEmlYgbqj80nv4DqNA0U1Jzhj3lSTnDAaw9eIJui/AwS/BHO86epX9fs6vReSbHyjjrDPRcc8+yVcyNJlRBadq5a1uV7qHehHR7CUBwQdNWhPOBEguVZ/
#qoEWb9+egk2/UJHiqGuZ9jQZeo26nTiNIuSRfwqiHuOoseqfsE3CBFV0Z5iviOxZZdWPE5nyuCmMMgzwj0nWBaVQZ274PhgtLNZWDv6M41hcM75RCoy0e8q17ndw6x08bI0AiCqyw/Vqe4fLdWA8pc8vaSjXLetnhK7WsuJ8yZIP5FqC93dEos0nZDki7woNkDdHA0NjyaRkmwtFe286RlZFzJVuSwxMwY65Uxym/hXyCk185S13c+5uzq0X3xOJ5JpYL8IrlihIOQdvRfeqDkgoJkKDZJp56T5AtXoY/So+2+2q3OjrDIrLEep+JJn3afk3CSSq4Z3HknCW2G/7dUaihPAi
#7Xr+GRSpiJTpp+mqRPsKGBPJwVZ/AWJLdumcbMmfuvynkBxgd62oTX7D1DCz1vychKp8GkuhJVRDwl8EjMeEo0AXYZStlZlVvumkhBqMlkRmyn4fgQeOdMEd4zu6ASeHpbkNba8s7qaqPzJTanAQs5KzSPhDLfuio9iZ9z2QZlRGZIj5EAc3K87SOHSQmfbzomO0tQG0xiq03Hw0NpxC0SWFMVpK82UJBm4pzVbGgoFwAU0JbmPgBkjHOqzJc7omUeS7TgDWkA3uSrUnaHrQRICHsRFQ1cIZHsA2Z+dfOFCzNQ1uYiIEekBQGcHXTVn050R5n0BuCJDEbG2hc1DIoyr4JknB
#HBtoDCrJU6Gi0VaCpXKbQLcCZYzfqA2YEXCpjUGyJbOim68W64AzljTgYK0OltfOKuBFUQ8d0KEubQ1Ys1yq2bH6HDXrVa0KFyjaMwbNDQgTlmCM2Yf9q7sh518aWx6DKbWZdL1v2XNNU/BVVb+Ns9M2G6xNV2ljYfuNaTatEE4fqlnzERYY6rhqKG+XG3qb7cdrbum3K203rb5VAZw4fw6dygaA6bS5MfyrXhuSinkXZ17BmbfimATQWCV19Nw1hFGiB8QcaZ6XIWL326jbnKmSn9fIGzNU6M8r9C1AwcApKk6/8MeaZUv9LMpRPsKUNu47tutXbNKv6tBrZVkvd9/mPWgn
#dKJ79gUOadpGxd3eTejd9bWaao6cQUODNFvkj/N80P9Ng3icJ7Yosb9ZXz6VWd98y6xbxoinM/KbPoK/Afzl1taj3tQOzjSGOQ6mtqw4VhM9wQVEzaoIBjfbgLqxGe+EHkFYHN07p1+g5kx254amrnpPcxCyFI2xYNwxdfAIvXw1GPgDd/DaOjPF5BvDlyHenLHd6XrPblw/Szd6cguHrOxgM3PYUe3hVzVsl/0Wvr+gXZcONG7+OsZyreZjGnfbY6Ffl9ztIjm5fNprNbFuQt1uKxnV+FyReugFOqyemVQuqeOmuiZYcRraqVRdJsCygBMTfGzwXQGUKUK7jkcGzta+n3NK
#eg+CLjqWk/poST2wsAUoku51Pek6mTKrtdBxIFNV0ZR6RRJAbKwkqhOrnFdWqZT6ZJF7+zRijHc1bgum9kCB7OiwR+M2LHV1LN93NaUfYlMtvF8gmWiAI3U9YWqsCp21OqrloZHgmEQ7QuMMgK0kE3s59pMCZKIkWXRchlq2esGtA1Qci28xjTAEk03+eqjYZQ/9caiOdSJdQrZAd5Sq/aEl5mhdneQ1yzpVFV+DxnlHsqT0U15F8F0XArjfRgS9PnzVQ7+jgf9nbQKtq7iH//uOHG4rLuNMx0bZTSXm0htxlgC9+Jhzlh3n19ff5+jCgTNyJ4cRC24WHU2nJcGP45W9e3I8
#6sUM0lWjqNO9vVXKe1RxmQ7ab7/7GpOQYr+Q3B9phsV3jRS0IBUZpTTO1ijlObu6pvmWtXW+PaMbMoU8snddYxpFVBBIsFB0DweDXl64CBZkLyVO0iUN3gFWie/DJ3SMMQsVqWdq81Mqn9WVMFCnuZOPDLKVQ1vav1D3zLy4zfaHBCKm4N24lDSyXTA1wBRIoLG24QTCB0rNfd+RQbWs/wFQSwMEFAAAAAgAAACcXRd2pIbCBQAAtA8AADAAAABTY3JpcHRzL0dVSS9SZXN0b3JlLUJhY2t1cERpYWxvZ0ZlYXR1cmVMaXN0cy5wczGNV9tu20YQfddXDBIBEhtR6LMTB3Z8
#KYQ2tiEpDQrDKNbkSNyYWqrclV3V9b93Zm8kJcWNHgRxuTuXs2fOjD687QF9xrM/rq5vZpOZfeLPWY3CoAYBpVwW5gn5G7ShRajuv2FmYFHVYAqEGrWpakzvRfawWUMuRVkteXVTmnHP2T+/mJ1NJzfzyfVVdHGhMrGmTdYPG9porAc6GMiKSmYIw6k1lIzsFo0lucYcvLOFLDEaXAtTjECo3G5di1o3G9diW1YiB11BJsoSa00RZigfkVLUUi3LkNe49/Zjb7FRmZGVgit8SqcuwXMb18xC8NxzDmuxGkb/t9rUZOmu70KGYxicCZVhORjt75n5TC4pA9rZV5uybLb1P7mw
#/Qu7njgsazSbWsHJM0Q33uF72DXafn4PjU3/66X30ut9+B4F5pS2hqcCCc2aUKpxKSn6bYA0q5QRUhFHDJQotIFKYbMLFX9XCzq5IC5tanyNDKfRqlBQ0k++wxV7V/Y2vQkohAZVNV40GkN46hEQG5eVccekYuLSRdXRwSNdOV+oKYSzyMHSg4GVyNGuuAhClDen09PPF/OLKVw63w0wrXhyXEglLVUWdbUKe/X4m67Uvqm5qJdoOpbcEgP1Wgwz8Yj576Lc4JVYoe5YeORlULzOmTdmRnC/JbTqlSjlP1QLETWulH0fX1ReNQJQYPagfYG3rlTaYiXYNrSbkO/cTkbgLpEu
#g2hhkMqNr3+9Lre8Ue6UFvMr9XhN1NQ78dQ8XGA3/Ix0rcPPVOaCqnKb3DVF440dqDYH8uhHLd0SzQoj7kukQu0i3zb+JE1W3PUjbr5C+yRks61e17imrLj2NBXd0AcBKf4Fg3NcCCrZLyR5N3XFMjZIICUON9tK+YAw4B1HPw0SZ3ldCsXG5II2st8EnuEXNGkXvjOxZiBu7O6U94X3gZ9wMgxwJaQDbBxLjT9gLWjKqxbTL3sQHB2C5cUhRq0ERVZQTpwgk9hlmngeuNyJtJQ6x3cVOR2iuKGXv+IWUv7hTo/5ZzzOiKWKBGL3QsdnXsfo+NA6SRhUVjepqK5eOiacZY/I
#aVlaOxxn0OW+qTuH3sK11c9FgIkFjpBw7YwCgAfcjrgviZK+yqp6sJ1V+LK2uiB1ON8J5sSH0yQD/8JX8obptevRz3vp3toU7yCN8t3/E14SQmGjiHRLAz9/J5uXTv/pLyhefLWBfNrIMncSUkruJZSLVwjQRfWk4B755g/0FqnDWJG/1jXmUepoOym80W05smo4teuYj6iXSKLYE7JD0iTJazwsEFru2R6Otqk/eANxd8sCq5/CMVxVynmQJBZQVJxwdE/6UFQbQ162McNoP3SurmSPYwdpTsMZdbIlKRQI8swctugdaBK+NF3Z7vdWd3U8FG1hslpX9W6lhxRrXFWPNn0i
#ocwtTPmGUMh4+Jmc6+82Sd3yGkUUePQit/sdEoahAeSQfox9xE1iSbdfOGGypHDR+qO/WW4dbBj9LiKjgwLfiTxIuCPsMTWK2dmGfK5cQd3Zscsxit6eDJP3DUHCQpcTdtGXUN/vnOTaru/EN47zmg/Jq74j2/8dYpmP5NnXgZZr1sFu+fusdVcryJ2bfx1HeO2zWO8otlY0xRdESuLxfnDhLInroaDYd0fkdyK4Hf6Q3IcYrOQndw6muOg0mrxfVvUFBd32P2Y3DEBL4ZrcFpGc3JJaCL5rXUonfqlPIxk6kDd4R6PNqcD74zjDkE7HfXcHmlg4wSNDmHKOjib6iv4tXNdf
#C2lwthYZDuMIFIbwICa7Xa6JhrlvYTluHA5fndbCi1ZcforZ5UMYbna60j717NRy5LONqCY26kGnwgatbsszjG3TzQneH0p2d6t756+p/dLV/7iB4t1BKTiXmhrwdo5/89+wNyn0LV/nNc0u9PeDVStlmraIlF5KLHMY/Cbu6Y8hj1NO3Qbh4gfJm8MN14ZEDfc/UEsDBBQAAAAIAAAAnF1IC5OA2gcAABsbAAAoAAAAU2NyaXB0cy9HVUkvU2V0LVdpbmRvd1RoZW1lUmVzb3VyY2VzLnBzMZ1ZbW/bOBL+nl9BbALYxsWGHbexnb0uznnb+jZucpF300PaD5RE2UJk0aCo
#pkbR/34zI8kS9WJvToMiFkU+8z4kp/88PmLw9Kz/frp/sGYWvU03m8AXEQv85UozqZjL1QvTK7EWzJGBVBHTknH29HDLXv3Qla+tiCkRyVg5grm+o30ZcrXtHSXg1zfW1ePsYTG7/0QDMy0U18BAfhMKcDZKuMLzQ+GySABDr8iLOTB1KRUKxEOXADZyEweEABNzER5TESIY0itmycB3rxDjUsXRiolQE8qL2AIne0tQKfoWsXMdQg7s26K37LFfwBpTx4HFBPVLp8emruuTikGwZYHkbi7ZWqglsIhWHHRin6fzOxbpbQBDnpJrEjdylL/RIK5Fkyz6bDmgMViCg9y+R1D8
#G/cDbgcCGAaRJOGCb6nOviND5slQXzAL5BfsNohBRDaDcbBryJ7IKBEbDBIw0C6ZOL++O2PTCAxtzuv32NNKhOCOgIfLmC+BSUTaCfeU0XRf4wpgT5CJ2U9hNGJz7odzEcbER0sZaH8TwSpJMbLxnRcwAJjL5s4LiQ2v4Fq94nrHLouWh+njdH6zuHlMOdDoAnRGqERc9rqSkagLOVgTBMwWuxBxq7BxJKJriOi5dBNNSO8TrWJxWhPq4CTGKSPcX4ExTgVVIpib5EdxcsbsBjz/cHdDL5bQ3UTsBc7Mg7Sb6MdO0HqpYt2icIlM/xfktc8DuSzDkdxHx78dHSNEIWdTVdEn
#xbRmNo8gjMHpZJY1gkCyekKJ0BFHXhyS3Zvl+ZGkK1d8zdr0G5+TNHR2A882hMzXk4pjOonuJ4RK6cc+sH/92K2D1DQHaDBPVvrI7shNH1jr2PO46PdbvzLkko64IxhhPw2IS6lcoWohoFIBFSHe9ZEqEMtkOT5lKYZIRYizPlIZ4rYZok+PqQg+ZYiZ2whxTk8RgntIRYifR7ufV1y5VVtnWpY1tJEMDW2kBuzLWGuIoip6wQ2sTgd3iPQ2Z9QC9fvnI8ewZzpSArr2I6zIzVYlxT1DoiFSGegjbn2GUCWgwWT03nlfBEpHSkAPkMNRUaAy0HAwHjq8CJSOlIAW4rs21ask
#D0VYAWgyRmpwqiVgK4KysW307iGnVKNoOEF6s1O8EZIBZCO92SneOZIR1xzpzU7x+kiGdwXSm51ij5CKQKMxUlMWr4Tzcim/7/dGWdj3SIbWI6Q3VE0KlEkRYtxH2ueBcuF1kAwnUmo1aSrXtjyoab1zKoE+HCG9PVzGSIeLAZyH16ZUZaAJkuEBB6kOyJTqYNwNx0h1QJYIhKObikFlD9vrDYzjemeUSnw5vF2kUs3hE/dQgT+8H7lIlR1XOnG0J2srgTHwkA4FxsEqMjxDKsNYviv2nUTelhCWo2QQXHJVdcJiFa/tZnntCZLBiDbeSrFCmILu5RpgIxnZYCM1hYyvA1Er
#brKhGEYunwscJEPi90iVsCEko1qXkBx6DCR6ykhXAVxI9qaeGA8GZ0bGpCN1SOYGUo6fwag/Mnb0dKSE9GfoYTwLNz9Ill1yjmSk1zlS45bOlbOqOuQjANJdaArXgW+i4fTgTszj5piP+tWj9w5rXzn0vHeOMCKJvyttw8VIwu2zRmrBm1KrZgfoIzUwwEt3Ff9GKbnv8Pp3A2IGblRrjhetWmH7/dHYfWeeXWmkhPOfWEQ5SFWev4tjxXDBiqLGmj3oj5yBebZJRko4T1yFfrjn2OHZk/Idh0YMJxRckVwTYabvsbZxmeywH6yFL7CWCbgD4ztxysDSK2lvd3V9bsHl8s8C
#RusrIJtXVFoJzhEcsqJ98ruS8Yb5YfG+2vtd6JswXmPDS6p2p8PyIMlXZlxpMcH0/uJBLPatJqmzhZ84KZ6u/UNs2T/yj/huLqsoawChos/WNoIzQC9tD/XmwvV5r9RR+3pxEYrXtoGNT/1iWnclQ6iRWihYm/6+VXJtaQWhkBsiUf85MeTXjsGhU+/947pGWLTyN9jmCrZmT4y17dgPXPbbB3Z2BlWo02MpyH2xJXZKTStGXSstqw203i52LgnuAwOHdfHw9KDkBnTbkh6s9fGPu/nFF+v+dvE0fbz5MvdhM46kp79kvD4tvlzFSoHkfwkVQZa2WPpOyAkfbPrdylCn3qYw
#3/HuLkWqCwZ31RbF0K8osj8NZinfW772g22rOT7ySWloGCJ3Mkc19gTt7a4beEo9XBlr7DperfxQgOgajpHYlXQVfw0xWThb+9+xYfxvvuE0BRuQ2XQC7aVMsT0ZGf1J5koWSgAMV0L5xGjXpM2am9SwTZq56bKkn0tNRPoK9rnLGqZZPy3hSf5Jur0XOKWYvZmhd0trTAplBpL58zrIJoFRIb6yNwN7B3SF5a7CxvRnNjcpaSVJ8rXrrKmbT7qFP+jKdivr+LZyZqRvtgijcPdSVLOieSmL7yR3yU3USs+MnzTRd2btot8qykGJCTWwjNqoZbG9fkdt7FaHdRE5M1xNA56+
#txewU3YfsBffPNUoxieJmJ/5OkiLAIqCuXcIhnUf+WsZ55GOJoWYgCDAf8k4lk7YObRoZ59n972kgu4mUPLlQnVyL2m1Le8iybxr39F7wpAX2KM524asnf0bDNQHcCaxoD69D0NTd4eB4wcQnhtcSiFMbXJzV8DH85P/oqlVN5G7R8ftdnVP+Xn0P1BLAwQUAAAACAAAAJxd39DTNDAEAABpCwAAIAAAAFNjcmlwdHMvR1VJL1Nob3ctQWJvdXREaWFsb2cucHMxpVZtb+I4EP7OrxhtkUikJtV+rW5PotDtoYUWAe32tKpOJjHFhxPnbGcp2+O/7/glkEDZ3dNFamjsmWce
#PzMe+7ezFuATT/+8vRtPB1P7ZZ4+UwUnGwV6Sc1fRlPozkWpIWWEi2dYCGnnSFFwlhDNRB63HNi4O+mOrmfXE7hb51TuMGdoLgpjSTisWZ6KNUIQDWKdu0Aem+QpMK0gEylaiq9UIpW4dfZ7a1HmiQGA6VKsI0uo73xebZiCSJJBsAv5ZWwGqKYyGCEq0UJuPrQXhCsaPu2tphulaRZ/tpyU/31qW/rwAdp5ybm1Du3bvrppGs02BYWoqxTN5nxzi5FgLKmiubaCfDSx10KuzuujPSHpuQ91RRSFf+Gu1NFtFcO+2qWiqk/kaiRSihRuqI66RXFfG90bn0HfLDFjOTVaImen
#rkOyIy4eArEFBG5hIbyCX+IWKCpivlUiWaEvb0rmPbb1MEb1Kh8GqR4M6AtTWvmY3qaunY1cIxP6nJlHy03t6xCi5hR/xB8jdNAZmeq4c1adsOHsQrmp8AD4UJPYlDrRyZLKeJB/FSsafCG2yJ5edyziB6bYnHGmDaGO/eK0A9tm3G3r+L/EYKO0bqQh51CQFB67oyEspMhgwbhLavuFZNwnvSdyjZUD0Zjo5S4/tvId/ykyzwhEE7JuOKMjctczEQ1FQjj7RtNHMxPZt7Vy9pKS1JZ5tQ0eM27+Jnb86fKyhxYaVfHTg7t4qiXLn3cGOV0HFjB0cjSz2SZ7srUo1WYbYTmX
#RWxY7QCNMIEnFtZ0WzBsHbwB7oziHheKBuGxxlOqfZlq0axXLBKm61X7Hwu0tqx41ylq7r9QC54jbmxclO2ygI1ClDKhjhKyjxzazMxOqkmI/CIa4kaNptFoIXVJsKzgfoBbHhHzasdqpjm9InYR9ZXt99vMW/i91sbqUrhLZvRFn3Z62BtVfoUUf9NED1m+Ou033htVfiuxYD92+uQtvIcRb1oWhZAWZ5DguRHZ90/8jU0VNTGFdVVqjW4nA/f2Rp3wsPq8TkeixZVyfk8/1Oy8u5Uc5piVVJJnU8EZNqRGd6/yFuN59NdIYM6HdKEdlz5WY/D2Roz7CDhCsGrPNGh79YEb
#uRM831ewxOOT+8O8nkIbt2dMapGmmkgdIQqWqoJ3S60LdXlx8cz0spzHicguJqRYMkkvkM37930654Lod28w8fk7yaQqil+gEdw06+Fe8rfWbnMJc5fxRqxaKbwZrqFvoyE1AvxhMeFaJQRvDyu6MXm12K0jFBPmE90cJNLecoI23iiw9Z1Dm+5PIdvDaIw+ENF/oOOidA4PwZNU9/3qIA/m5HfXs5+0+NiYuktZEB7ebU61cVSFYcuqznyywOtMdRu00qjmCk+c7cdd2rL7n6d9T3BOCkXTH5z35ml295qSrW3rO1BLAwQUAAAACAAAAJxd9sG9fzgIAACAGQAAJwAAAFNj
#cmlwdHMvR1VJL1Nob3ctQXBwU2VsZWN0aW9uV2luZG93LnBzMc1YbW8bNxL+rl9B1AYkod5Fgfvma4tacpzT1bYMSW5yCIyA1lISz9RSJblWdIn+e2f4sst9Ua7XOxQnII60O++ceWY435/1CHzS+T/upw/zydz+ws811ztBD5qYDSN0txN8SQ2XeaKZYEv8RjJOhVwTmmdEsaVUmSNeynzF1ZZlpCTVac+pmT4uHh4XlZb5QRu2Te8LIeizYB/875GUgtH8KSULEOj1KKYLYf4ayY/MIpNrTahiRBup4BXPybleKr4zl3NrBcuudjuw4+zH3qrInQPzjdwn8Hge7HzH80zu
#yWdr31WWJYvDjpHkSmu2fRaHe7pl5AHsYLmxWm8UPNlL9XIRPx2DBRdOlB5RzcgXMi1Mgk66MJwXmulrql7uZMbID+QtM2jGY/TU0tk/Z9ZMIl+ZgvMgfEW2FLzbO1PZJ66NdlIDyQ/kPEdd+BDIByEQbwvurBp6D/Fj1CH61ZTT5Exv4D8Mw6APVlIxdaT9YU2CVeqlDBvSrYaWWMw2apYbptJJ/ipf2OADtSfy9Lm0J/2Fa/7MBTdoWt/+EqxPjnXlx1772xJlk8/+ybHnA3sraUbeX93dkpWSW7LiwsX9/BPdCn8uY5kbOFiSPFCzKS2Pk2YOZm8pSWZ0X+MGTjDcLGRy
#K5dU8H+x7D2+SexfS+XoFaMZU8AR0v/9VuC/mX3+dHk5BgoDIfGvJ9N0bhTP1yVBzvYDK3DoYlE/1HOfK5UCn5zpHWRbsUvRoFIWBmXgbRr2qjiueE6FqMl1ROlYSM0GMW1IXGaI3Ofgm5G1rIUE4SbO3T+Spk5WOrUKOnL19+YBWJk4DgCbLZsxLQu1ZJok3toQv6RWtrUi9nUNgKQfaM7w+IN9VcVchbe+XM4hcZYvV0KM5KdOhnH1PrDIXBwmuTZwFCw7xTdtEJX6HHKOTN6trnwdGATkAuTZJM8QZqXqZLt1ROhdSRgEGG4EG9FuxoV/6Yl90iwUXb7YRiKoNr6HAKLb
#YD2DxyuwQ2/4yiRLQP8Xomi+ZlWv6cUI0wb3WxAaOsI4iAyIaXm/Pyvzpd0W8TNjGJevdcZgKyRRoSE2ri8WSiGS8HAyCaYLoo6BIupVSu+nizd1jY+7DADAafTd0B8NSAtn4/qwZka7kET2gELDUhfgH101hx6Ip4fNR0fl5VtOS0VV+c3EOIHNTQjqwvkGJC02iCogO6J9UFwqEA3oNILkWCtZ5NkFKVsEdIBKU1mD6XjDRQYhB4BiVA2GkfkAPNOV9bp29CUUNcssnWibLJCHCca5BCswe81MSUoS9itkvSrYsNn4zsiVAUd3BsEQeAglaAaRqyojiM2IV04JyIXuc0EM
#38K5ywLIV5Am5C/fQaZDHWe6DoY1j946RIsNs2+SBUiDUQSlJPcyHwm5fAG6dvPGkDhfKsFdndxnClMKEtBsqLEp6mJD9hTSP8e5LrgcHHaJjz3X+dmSayezO6Y1XTNEufCdDNA3gIhcCzf3JT+zA+k36hyIMK9vKHT0zLP2h+g/IM4pGW/QCUuBpKPCGHjVn/7cJ8lkiV8tAfxyHSd0hWi4a0fnMbdQECAAsabCjhUG2YbEbCCl1xtoijqwQDJsINMEVAoMwVzDL41h3FPonEVuuEAZHSpDnrJXBBt7JmsJLCCBwXwMkjKZswsigV3tOYyn7x5uACE4GJMpune2GUDWtD24
#tct4xNY875jZThcQVNyKCtB7HH4teIqZQuUnR7t6wS8kTOsgebLdSWWH6Wtm4PT1DSTZ3zWeca0pXn61wsvnt3g4cW3BK24AgD1pkH5pS74XAegMgfhrXWy/YXmJsJTABGdToXLrv+hgvjIhEq7SqNht6DODM7UTHAIYhXBBNu0QKLtC+cWyJ9Pnf4IeGH6V3MEsewjXQnsT+kJupHpDl5tA1hjQlpVx92wfiBp4j/O1kgK+IDUcRLeMNMzh4OjHNLLiBDkMdb9QUbT7y1Vh5NaWffTVu8eZhhaDUoO/Fw1twxPqFnTtLIPjmmSeoUaLt8k7uEUCckAS7Qrjw1FFyb+2V857
#aUobAKox2n0rWgP+WMfIT4Og7pRRtZL7WP085QNcuhd85yPMXP6FgaojwuYgWDTXlXPzh2/KQTecqaX95qkmqd0cIZNqg90z29BX6Px24uua8srYWt5kjrxjZB0FzqSMbhTnakqPBvZEdJTVjEEz/KDY6uk/K8fhaU+75hPIjUFpXycoHuPC/huH68cfH87GUgi60yzr12/Db2zD8E1H1+d3NPHjnYQrzy1bGdcbr+FqN2jdMtNrRdd3cGUPF0I/m8WXHSvNJ2MkAY6ZYQ5gLCAydofTjlZzDLHzimNIoLk1672FL0+dGwkroF4xFtJjouZm4aRrZQv//3XOduDf512rU9ZO
#L7pAHE/cUZsxqbM0r6ZOPFZxnFw6WuKB/T9F0/yfFFk3+Ddj2b3eio39Fq31bA7C//2+qu1u/ckX8g6HubLvAmKTI/ZsS1R27cec/wo3kRg77K4GQ7Yle242eLHQAJUIJCuSSzcv7HFQDArrF6PYDAhSgZsxuCZ814xDQIN4NxQ+jcnuWL97JTlMqwO/iwAXNF0x0DZjW/lKAafjdW4jUPXJvHUDO623a1VsV0rR74i6nILxJj6za+kaYISs9htGN4PZ61vYf2lodACfZAA1AulGHic4jUGa4iIQHNfG15JXZWvCTUAzS2Tr6E+6XtfqtdmdKl/tTRAnXu+k20dgyOsb/LD0
#DGHztiO7i+igtg+y3S6spF0Uvbgl5la0P+zYOHesDf8Xu+eqhcbb59N7xtIdHw/vfe/Y+w1QSwMEFAAAAAgAAACcXQjAyppKDAAAkjEAAB8AAABTY3JpcHRzL0dVSS9TaG93LUFwcGx5TW9kYWwucHMx1Vp7c+O2Ef/fnwL1acZSI9KPptPkpteJ/Eo8OcceyXeXzs1NBiIhCTVEsABoWU393bt4kARfelyuk1aT+CRysbtY/Haxu8BfXx0g+ISTv/90dz+5mZhf+nNJZcrwWiK1IGjJY8xQKvhcECnRiiYxX6HVgjKCJGEkUiRG0QIncyIRFgThNGWUxOGB5X4/Go9urx6u
#xuhulRBRCHkA3jxVlCfA3nFVC6wQXyW+ZJzEiCqJ+BMRoFST7U3yxB/JmEiFhbp6ThkXnpibJKYRVqDbakGAq/BYywXPWIxElpiH+dhAWF5oxkAnPFMwSE9qTZN5PtPw4NXfDmZZEukJoMmCr4KRJrk1jH814lMs8BL1C1U+3usHBNj1b2FWWHGxftObYSbJ4FNJNVlLRZbhB2MS6f791DPWQ29QL8kYG+7LdMo5+9RrNZXmaegN9cD8NX9GcRw8rFOCgpGUZDll659AEroH85BEYT3zay17xcXj0H96AWyHTv9zLAn6N7rLVPATKF5y72WSyEssHsFkBHT4nihtwnfe05L4
#FbrUU1zShGh8gNIWMZaTeWLlASM6Q31rrQH6FTm7vSACM9S/ZSRoql5/n1E34sUXo1cyh5rm5AtD5JlKJZ1MR+MWxDw0kj1lBg4I+qPE2vtVZ+ENCq/hH23o/pEB052lOhpUBltR9tWgxrhuk1D7M1YRgD+0COh/xAa4n34ttAjfU0mnlFGlFToyvxg5Qi9VuS8HzW+R5g2mtU8q5nzLcYx+Ht2+RTPBl2gGQcOa7xkvmVv0C54oQA4K7rFaFOtjvOnCOpudxgQmsMQoGONVhQeMhymoBx685RFm9F8k/lm/CcxfQ2XpBcGxgXvuYj8vmf5/bJ5/ev36AigUGMe9vrkLJ0qA
#0xcECVn1DcOBtUp1UXsmSBQ4rDvyLaA6S0OtVcFQ26fvFBt45ptRiIqswtwShReMS9IfNE09IcqhVfEqbAErVPng3ROn3rTCIgp5w/eDhFlYHW8hlEDM4JmIiFULZhBYjg/67Th/iQI3kYqBg0r8qEQTXxwgDL27Ae8HjknuvD7GbpJ7t7fd44RoQFUmXHpjG7Xzyipo+TJlRLvXLgxr1G0MJ4qkesTVNl45YReTC56Bq4md+DjaNla5Bc7xdlYe7WZbPVDFts+wRr+Z5S3IxfN9mLoRm9neRDzZg6cmzxmaAWMCm7HaBRseZQuHt+DPOzHQhJXxJoacq2TbHBxZZeyPfEa3
#D3VUbqR27EmWplyALsmjtggKzN9tPBrGu8BJRNgOuud0RwM/GtwkVFGzRyCaBEVSC/mQIltDQ8cWuTUC1MZdcMZwKkncMrJ09fCBPCu3Qz4InEhmUisU/EjWKPctAikm7E8djAp334GX7/IouOZiidVIzCX6rn8yRCfbokD4HrNMZ3EnTUKTxdwkV0JwMdGGriac3vaVpWWdATs5m+LoEc24cCl+MGLMZQTd6lzk495425jJxPu9KBMCNgE91yHqKa4w098l/JDO8GW2s2VdihHdA76Q/TvVLnUF80HeT5CjRFq3Y0MIMEcPeK7tmkKSRGE31QaV2TTQRPAaJKbcKrTTVIAZ
#zN7TqX1UFR5uVKm7r7pOuYt1hwJQ12K2AOMzRDAkEkbVPlmm4EHYTg+dDtEMEm9XnzEs3fPIOh/xzNNLI5UXBqUKKJgrQDZkKR/B2AvIxsYwy7jfr1gcBeh0gI4rdkd/RKcnMLIoKk681GcHJ9H6eAYAokhPPSVQq0KJ6bKdpd2MpM7nHgloAmkM8Ep5IulTCTvnG5f86qlIcF4Ocq/K17lwpyyNTTVsnia6njMFdgEDeFWsxRTrHFItqK2PfXS1RJxsapCywf+kJdFeo10um0JxTp7tV4OwPbyvZOVZ8qacRnUWU6JWhCTwkDxRnrnp65k3JmWk+wCATB7M86m/2Sk81T2I
#tY5tuEY5thWiKNCKFkYqcFvN0qdQaOecQe42EFcH69lDLW+7GXpwvjh6ULE6GzlsRX3Ny6oKf1XVIXexltKiHe/6r8P8OEuKfhQgV4NxLrTMDY5USSW8cvmczGmS18y1eu5hoUsycFhvwL2gXMA+D9M8L+QOUVFubyizmntc1cAzTFkmiIWAw1Vu9WuoW+HdtSXR1qy8hkUZkyV/wiynaBR47v17IuhM98tA23cJfgJyDDmOlmc7SA2OHSMqAio/YIFce43kDShAvSD/zOAxiZtdjvamlfGJIOGqgJ5N+cY5o7auiLNxV6+wVV+r8wcMJbTeOQsFAExQpVO5AN0ZzpIIwuR8
#qANlAk8ihukSBkSZDBvsJlp6MGEai8EtZYxKAoluLNE3JyfNVk4HNuutnMbAxuARUD7pDsegQdvZ5mnY4wPgmwQ/cNhvDw83LbPZ16MiFfaS7EK57UHjtGaQPfLzWp7dymFzpl7J8Ftn2ROmwrqBuKCD7nc1y/Yk2OB7khCBma3FgGgTaH1Yb+5r649xj4aI1nbg1iLxB9NeOhrskKvaAU5m1Tg2I9J67euaDUu2wllrZcW7kPcWT0FiKy14q0ke+3rypnMNu4FmcElmBLbGuAxilkubWr7gjebQk6PAFGw8JyoX0cjlnSpNBzTWazzd5JVm5QtUtUAtgHDlmzX00oeDFiDt
#vFY2BHzAItHp6uHEDIRwTqLMGGeFdf2m2TCA9NR0+1AmIWahUbKG6LjENPEOU9CKQPGiAZOfHR0eNAGyqRuTo/YjcBSfTp6vRn/6dk8OsE7E5QktvVsSUxxOOKMxhBUuzkUmF64h3E5ryFxr2jaX7fdrwZe2q9w/fEW++fb0LD4cNOGwuUu2g5PWxlzky3G0q6iie7aXMDeqQ1wZHqrpjEtzNV635iJtgOzg2OXQ/hbmwJtXjbEpeGrZFtGti74chIfNffO3AvUv56P/b6AqDS8NhTcblqEdlKYlJI/KOrqVysUZTfcl3aRQvMm0qLw796E9Aac/+7hPnqbD9mG512RV9xT/
#3a4bSzGJz/K3z5lTB/tmPOpWeB9xl0SBBNlkv3OsbQTAEhfBPzjkEkeoLbp17pc23kB9V2x7C/xE0FT3Jdy+h2QW6VaQbmyt/9CMNl96V5hYcU0jFZlld0q5j+X2WbgHMM5ji0pNSHRY+7+lmD60XW/Tq7YflDko0ymmzkD9jKw1EVbTlriuD8kFZ9Iofs549OiCeltEnubTO+z1843m7OTsbICsGi3AcmM+CECizsyg+tHfW7IFoLwGZSb6DAXqs7NWiglR+fHtWKfCBNKBxv7TOqdyd7u3Lev1EJwmTa/nZqM6bJ/vXYojW7SdhN/8uZXkFos5TVpM+7Cg0WMCa+wsejJE
#Z0NUnnpUGNXO38KLBWUxTC8cxXEfxAzqd13yTxUmTf9qHg523sioNYa2tAf261qNSQJloNexemnrwbnj/c6+gNnYX6Nev/dLePUcEXPNK3R+NKjC7/ev6LcGi8/nsWN18r+X8EVfn01Po3rC96X3H53n7Liavyl0Gzw2avE2bFZ9yx5LmvTftq9018/u3kgfT6NpphTIhqeC6ONtxGjy2D2d1qNQJTJSF/vOnNLUZUwJwrkgKmVG3LuWeOAO4MP8clV+Ta3evdK8cnR+3pbjMdm8NLckycaG9jybH3XyeK+PKSPMRozOk6XV/eiCmJPRzkH+jvR1J9U+W4D973TQFmxbjFtK
#qQ6oSxplii+NVbyv98XhLMgHxJnmXEXUEPV3MWrNXX/3faJ5jc1osuXcvrxQ2TqiedDYMqB6WSS8kVeJrjbiwuGqyr409m13mHRunQ9cPmZESO+wKL8do3f+Xy4YAKjffhWwemXPAaoKpDYWfk+uPXjUs0d7rJCfJh8ulErl6+PjOVWLbBpGfHk8xumCCnIMip2eXpIp41gdm0gijwH35cbcWspU+RtAerd63glWh0B1suVqfJbFXqEP5s65f9VcZInpI/bN8XQOCCqRJGowRBGw0a/12/wuJNRayRqtMKSVUGwtEJZoxNRX118PnRSesHV+HFW0Ma3Hojt9gXxFwTJGYN69
#NLfIYa9WNMmIaSDxTEGofrKZgpMdHjTmaQ1hlNy08nUfaZz9/hJa4zbQ7TtP/aihlXaT35R3dipL7HmLOfKBHIPxuXnSfT821KSXhrLf8L2uO7Cv0A80JsX1bHvzw4oza+2da266H908ezXa/cYb02VyuvkwrXo11rPkwcvBfwBQSwMEFAAAAAgAAACcXUPwZdsSBwAAUBUAABsAAABTY3JpcHRzL0dVSS9TaG93LUJ1YmJsZS5wczGtWG1v2zYQ/u5fwbUGLAGRlrTol6Ae4DjJaiyOjdhrOwTBQEt0zEUSBZKyq27977ujKFkvdtagC9DGFu+F96Lnucv71z1/8cftbL6Y
#LHoEfj7wkCmiN4wEmZQs0VFOQq7SiOYsJKtstYoYSUWapX6v519eLcZ3k/lyMrs12uNIKKteFyU7rjeEEhULAR/WNGSeyDShCY+p5iIhzps3p7FyfTJZo7Yx5k3imIWcakYUGAg2hCuSKRaeGAeFZXgUoNOQ8ERpau6L3hrmfWNvuQHhdZYExiMq0igCRZppgXL4NSernCw2YuddmPsPIBgeMwm2QpBPCI2UMNZWDDxuxRMYiGmSGV0tMFcxV40UMCqjHLM1H92NplfLqztSRWZMQcwqZQFf8zK2RvKeDbFKprG0j5iMkpykLAl58lio20DAGsZAlBZpykK819Xn0XR+c1XV
#38Z+/KRWmt7rX3pVTusifxullEoaE8d8xp/7OT5gmklnCimlWsh82F/DjZj7sJcq6v3Qb+bJ7ZlffE2cvgokT/V54WyJkbnWJf4cOPYXELDjPidChqSfZFFkZL7tnXmJ0C35OVYGPBLJdCaTuvT+0sQTkhxT9scbHoXHL10ITdQMiogXMzl6TrZx+67MROHLid3QMVbE0I76iHoj6P9wo2XGCoP9oqPnNGERnhzLRyGMPT2D7h6SW7bzZqu/WKDJIleaxf4nnoRip/wp5tgfVQ1/KTIwVX1vGPKvpYjB2n1ohB7qt/FnKQ24zpsKSwHip81nl5kswAoMtS5THj2cnyds59xj
#Oy1Sit/R9ZRHEVcsEEmoEOlct2l5FIZ/jkWcRvBihM6+I7plKPuuEnlp43xv83x7WRt9c7t19i/YI0+qijjtpP0+uYpYDBQDWbJFmEuRMqnzkyo3bg9a8n2bpS4LRgIoI1rSRHGw0gTNDU+QAIKNkAjxK7FlKEzlI9MECqGliA4xGGI/mv00v7aWlM4NS+BTgGkGPGQ9FVYRryv4th6MqdILEE+F6BiVAhwvGbEC7JOSZYGiADUoaq/5I/QVqhl7oW0yQxGJNQXIb7Fesi0XmQJyUBBDUnoEvLecBLcrXu4Sn5DtGHhjRgNrirFAAxORsMa1s5LVMS0RTR4z+lgUXhi+PpDY
#Pdktzdm4OLJMXFiyz2widxsOuT0wO0QRsi0kJwC+MjS+5xakEowxLtmk6XvKlCqvil41+6JJXDy0dI1JR2YF7qo598klW9Ms0grFypHENFsEqQvJqy2HRJniswjwCR4FG8gMU6+gFvAy6+ZNSohYFDBQ3SjJ4hWEAHm0AFHPgGQxhauRLVccv9ty4cTibThyu18Zijn0UhaTLY0yU/Yza7EZyrvST5v5a1MP8Ro1I/04v8i0BlR9uQrxbA3IYFzkhyi6ZeFPA+K1ckLeNqaJuvWXTBPIOvVhogU79obVh4d+4+YnvRcPK1pCIR76ZZxD4vzKtLe0vYKheL+xnAyKWD5C39hM
#DNyXewNce+i3Ezck7+oTEvCJt8xTKMoIXvt4FeW3YJnMJVMAlEbzGn3thHw6qT8dQ3ed2ERdUJgZ/yGAwd4tMkNrHGokrTsJHZkWC5L4QmOcAjBLaADB25tTAMQm13yAWBfBBt4B4t3RXUMX9LbAFEvh3QgY3PlXFn7GE8/8b6QKeckAJ2WNsz/HEf67M8+BesYgoVnFTpMZTIpY0EoAGd0YtLStZV6f2pqTTbvbplQ+AR3jrSqDN4KGjr2Y29uz7ZonZo2oGS+EfLNXOaVsnWmXCGjDJu9eg28suGM7DmUG7n6w22u63UDwsV9arcOn9fuajCwwByZxuJUA7gN4hgLebewN
#nmyY5NoAWUkWJVHsTF66s8JNKTdstVZ18n8PGDjuuF2bVtCMf8Vpagek47NoBSlzyWOu+ZbBR9SqGfBHUQSyBhUAx1gS5NWIXJMyalVIIDG4BTIe1EUWGqaEcrrr6CNLYsxFEjvpPCh7oG8PhlTKT6HckNOlaAT4ERKLS/RsvVbGs3dWPzbzfatVe40EwRSMYTVGYAP5MATDJsskVI25e8Ss7WbmuLOaFMarncMI1fYMc6yrPNnzVgYPeCss7pe7wkQXA/fuYVuhKpOs06ILAK5yabDLyfn5HAZszPgEJsCEY7MeP3Pd9gv8iYeApMPS8yVTHEZgdOSbo3bolXzx1R8FOqNR
#S9Tm5oOQ/Ct0Rq3ITsOM17iFS34mb2q5wJF1kvzwWlezVW52p50Ds8GddR4byMD1DHv+uTXt7anbUf6fNsC31QZY65AfXpYmidtcxb5nbzuyCqZ78Hp2t6wt+Af/nHK8zssNUhsOsLjLUQ00L43WMWv+BAYFCcPtgcLZMci5n8IQAc+m9ItzBmlpjUnl2n3AOGLPkgdPNeSp/yXM5vWYNiCy1A6uqv8CUEsDBBQAAAAIAAAAnF0e07yo4RUAAEBmAAAtAAAAU2NyaXB0cy9HVUkvU2hvdy1JbXBvcnRFeHBvcnRDb25maWdXaW5kb3cucHMx7T39c9u4lb/nr8AonpO0a+ri
#7e7dTLa+iWM7rdo49kTezXY8mhwtQRbXFKmSVBw18f9+7wMgABKUKNvd7t1cOq0pEnh47+HhfeEB/ePzZwL+DUZ/e3d+MRqO6Bf+OwuXuQgTESWFzJIwFtFimWbFv8vP+EdMwkLepNlaDE9Er3u0XMYRvIrSJO/ui+5onRdyIS7vZHgLL0qg3RO5jNP1QiaFGMmiiJKbvNsXRSqiIhfH8yxdyMGveZqIIguTPCaI4lauB88YzZPT0fH74cXl8PxdCfRyLg06eZEhUPgbrkWYiwI+wvN1LA0lw5NcrHI5FbM0E8EkTYowSnIxmcvJLdI8LUHPw3zOneM0vV0tEV6Wrm7m6aqA
#xygXsyiWP4o0idc0VBxey1jk8/QuQarwFYyUCWipKZLTwbPn//VstkomRN2fZBEMibenxNpjRcpbBPVXuRZfCJ1lmIWLXonZ1QX+lkBR7wwwDgvo0R+bz8yH8Z6GRl/6zMX8Liomc9ErP/bVGDRFzlyKLyKTxSpLRNeHo9v23gBxBWALFG6s295vlpYtsEwX08NAnMpZuIoLA6NkgWp0/+z+2bM/Nq2JEcwrCIhYpFMQIy1zQS5jyXM5jcI4vSG54uUCCAj4wYsGf4C0zaKbVUY8cwUBobuSQG0/RMk0vbOlQFhiwLwbcKNc/R3vnd8lMjPr7uo6TePx3k+5zE/C7PYsncr9
#uqxcRkXse38By3JZ1D5cjUvximQuDsWrrYqgQQF4QZ9EOa68aWUIu3G5PI2cn0hYzDE1/XLvoeWIeE1rC9r0cPFdWqomwAXXPZN5Ht7I1+nn89tu3146z2mWRPpJZjEoGOiRIqfFHfGdmuzpj4diL1nFsfPyQ5gfxZkMp+ufozxCxQKtZmGcS2pWZGtrKdqQaEIHb2CYd7Dse90zFMFz/q5QxH/RDJa16mav6m04lJ0G9C6Ko2ItAvl30VVtrDH0OEGSFs1Aq6MTBkwFzOwyBA0Ej8PkU3ore1chTcv4i/DhcWiwEPcuHmZpq/Ur6M8EwcMqv9ez9jYNp+KXo7O3YgbCLHIY
#fBGS8ubp4RcXYTFHZueTLFoWL+trcUTNGKhhgdU5QIuCL3uXMi8Cemd979tcofVuRE3o5yaptNFhRM6iPAepVv3AkAa0hJsAnGZZmlELbPp6VRTwqXv+164IhhN8pAbwi6ZJzZb4Ks5XRfBOS3JVykQA5kfsJgsk5o+QhuM0jsE9kVOUB5hzM911udCKvlyKSib2PocLVAHIKpjcAjVSbb5E8D68c5pDU0CpuEyDt+kkjKN/yOkv+CWg/6VW3B7pB+4dlir6l0WM/31P78cvXx5DiwKIVZ+H54MR6aiyQSLvegSw3/cph2l8Y0HXBuAM1PtqOUBsSkAo/D2FUP+ZYc8sAm8o
#doByo8FxnOay13f4BeMNWCK0OqL3oMUDHhz8sIV8L/N0lU1AWQesExnRYGWZHuEYIr1Ej9Ml+1DH6IfhgtDWOi/WINS0cPH7Arw1pXBFnrLbdp1+hiFvZEEtCsRkKoAvS3S4fNxDIHqgEcF3lKwmo3dVrJdyXOUyCkyWxvCgQIwrKrgGvqaMkZ0lswZH02nrofY92PeretCvBi/S5Qo5IpIQGQR+C1ri3Eww6w9gBT2Y98bw0IdL+bno9gf4Z2Nj9hwqrfmlkqoCu74OSag8A8EXZXnKlsirj2cpCNRbOStYi52AFe59YQgnWXhzBnqj10djoQiHPuC3KbnQEiOWIMwT20He
#058uwoQchApOx/ZnjZglgOR18NpKYSmRkw0DQOghLFfJlgWQe9IDgJ0KRAAn9B9RjktEUcVO2bMxImzaH4p38i44v/4V3FDRJD+jIpzcEuIeEINzQAyeyVrUtUoJxGoGiuVn0ITg7XkBgiK6iXywLufR5DYBk6VU3It9/M/Bd2quHKZoBlgDXLejVq8Ou+dA63nW+jUD2dsaigVluIDT2neAD3MaE+QLxKbIVtL5uiM7vndhvwHER2BroP/B97UvH2R0My88sM1HhH4mp9FqUemdyRsIaJOpLeul8uuAO//mBqxtmnUqCs7jnZtImphTVXhVFhmv121ymhDg5ibny3DCjsCL
#wX/8UPt8CaHOZbRsmmR/1Kiowb5FtOx6/AifjB/Po3iayYTUN4zd9zlLllSjFlLLGLkYfoInHNdlbTWUIQer+vYKeTyuWxX+qlRti3WCLV/H6eS2EU6pt70YNHezZfa7Tc0eIII1KK2X1x++o/X1YgMsI1+tJR0k8fsfwBGVIK/06z9/sETHy9EPWbhcYkbAg7P1GdDGx4qUN0igNYZXFL3SbJu0qkTrcbzQLMPHsoATOLl2nMb09nWR1O3o+S3b7dKEhslExt6mx/zJaU5QLW1uR/V2C/QUjmMQAO0bXIbIbwx5fuQXytHVYaVBpLEv4+PprzyNP8NqBRfqNJ+ES4mpS+MX
#IUhQQeyslGzkxN5eDm6drChZOSCjg2E4w+uirLXAhudA4VSPGwYYep5QrqpXm9qm2ABIi8B3VxHZ/7pY8N5E7SUDg0SSMPSthCDGiaX4cmaPjNErFQ61dexooOoKscwba3VPA2UiaabL8b89JFXjePc0gm4Bq2GFESzIygsPOdhev9JdMNXpZKFH6oOdxGuZdyztCamR8R6AyI2v2a+wE7/6WYrqh5haAihVkoe52DiI8mZsypipZDd0cXjsKlYHQeI5dQBZ8UtTlaXYr5GtlATVSc9H5nOtzOdPkSL3jC1G7rC8cAY1PDfZq1p/myuaQAeMzQEzdwvujhoLJ7AGFnWZA5vM
#CzTwpDctYK5KZJRVR5RzfIySldT4EOBFaVrraFxZsMcVgVL47CZS/KFZqFQ+gMYcXEKIzwp9BgHOKiON7jT3zNq3GFYKZAxSpEG9YQDD6Y/i5zBeSR12VBwPX04M3ZQdKE4X16mHYi3Xw2QqP4vgpiDN04Z29PeWfsr1SipJ0r3pBWpJ/+jiYFwDZmRzFrFWcaAbDuY+VLZOBADdzHqX6fVf5TT8fqSjotfcZV9VbPW9tkdqta0SiInDbKS32+h1i+4U42Dv8wI8CwSB6S/11tGWU6LIUZcleMPkroMFCWDXYnMdx4qw3ttjkgBs7YJCceAozwqqjhR0HUJt3HwcGHBMkkUL
#4zoqfoAwvZeL9FMYjybpUhJmvt2oI0+7rjE0XjjtqalArzHcB93Lck1WJvMCdMNFGiVFmW32kPXe084mywenPVmc47LHsIhSO7a+Eaw0SpWsmygHf/p1OLldLTcT5mvpkuZr0Z640W20dEexiCMrXlLoG2gDjXkRUvomBr5k22bP07Q6gZ4m7cmsjOGfQM8ITfRpxesOWtO8Rzpz5ElmYYLCr4b3eBPT0XhlDqq6zW6YxL0G6NtSUOLr8u1htXDkvgaAiwA2gqiUjdRhGJOzEY63cKTCYk/fzcUfq8UizKJ/SKwAmZoBci0ZYZaF6Puqup98jnVSU8mbyThzXBa0SnBfEFqU
#kDsedDsm+Q+OC8JrqL9aRiBFWb2kyMB083a8ydhkqImG8V7dsjtCw8VQ3t0OxQ1E+lXPA6dfC+N0D3Yu1a8BLrBaeMbjXjmNKOukX9Di87s0e3GUyAMl20auGCT5CpjQg6Cg5zPvDtq6fuoK5nqskfL1quVnX6DQMiLftslPM/8Q8vEqgxi4wMduxYc7eDBQ8ga6IniTZouwOMpAiGHSehZjriquxJiWXcM3kwDdGYk3YRxfgwXAJE6/Qt93D6YP1Mkyk8tuk5vbKAFej6OFDHj7PVoKDNSjOEa68seKgIG4Qa525bsB+vuXK1c1pEvOdbmGr2dqPdj6vAaLLsPE4Onx4IAQ
#9NUp1iKaNOxWLDynxg5Ahepzob0pcU2eEpaUpmhNYpnnIirwdw5O11JCyBeKT+SGFPOQPqC/FYprhT+8iG4SGGEqrteWbdnHcoqo7BDDcHKqMnc1d86phWngj8cJHFupyzpMYh3t+plKKu8C9UDuP5zdDhzL69guAVX/76mm34bpWLCad0YLVGd/OQcj9MLlHCYv4eBXECeBJZi2W6XQc/vbvdsinV9kchZ9ri16Tb8Zvu9qXxyoOrx20RgL7tr576TjJrLbKAMqIPLUBG/09F6vonjKpeNLmQWlq2X7cgVuitoOHfk/FZ/NODrtfTcaPKjuATe4a2R8QO8y/w7Fi/3KN/Kk
#fV/bOXpTu5rWmrVyyFrWT3e5csOBcavteAwxdNwOksRDWIO5oqXf2yVtbCeeBpt3qYNPzXGweLuBDW5I025kblznhD2iywvzpRU3HoLUu7SCVo0hHm/fO7ovOtM4bAlbfDnHJiGuhdRcP7Vp5ZOUgMrh9Qr2MTRiI8oy/1wf7bC/mp28SlV/WVP0tBtr3pp5+DqcOkv4OR2PUYoHFSnrNTwCk87wfA/QwG7CPAQHQoK5C2PR6wyng/NE7gv4e3mXdvr7Io1RzWHJdA4aLBFzeCF+XeUFuCESgWF1HasNzT7AhcyVwksEOdBfgBXoiq8CBPgUdKYuUAGj87FMQv5m+4L1KiV3
#h5DR55eKiK/iAziW0sLbJtcqDfkIdNiWreZ87iSJlIo3yQaWwCgTmPCHzz8NxURTt+msFCwFnPkZJh0KxJ9kWMPPOzDBWQ6eIAiDsp6CSnanKQg2UB7hQaqCnc99MH0FmDBcmE65YjorB2QJMyOIv6/kStLJMrCbKbmcKHTrslkJhdvbLqzKhKAMirt0BbN8LQlMIpsX3W+17Vo3rpe1TdNyIxwcB55hRi/flMfEYg0VpsVrby87pdkI2tHFja2aavRMRQST85ecC0UvRsegAtIFr4bxqy/C2T1xeaAjMBx5Hei3l2nJS6tqnEvNA2c8d/RgVZ0Cz3bvbovMl9ZTut761Gah
#vZXhJ8oUGnFGQcYq38UiTKYB+rYsh3iIj7QvluGhzVHhXLNI/5/YeNvZGW2XddzmheyQQ9yWJdqWJ9y+rXcotucQLX+uERM3YdJXudQH7Co27g8ihxrSM45+eKodw/ZZOUXs1i3GFruE1enwp/Nsep+Lo42pll4uZVOepC9iVhJuqb9a/WCCZ6gYQnEXZgkIJvP3CbYu9ya1tJU5BwXomQX0JsYiube87vT6C2jvy5f7MrNHVWdYXecbi+dr697plq3PQx9sRxSfaDvUn/valV2ehJWPXb6cmGKXl5hNH02xYYWvWzZc1f6sB5cKe59oJ7YK6QHcrabMfKytjmLE0EfFxq+N
#nN2213tYa9QiFODwOxdlMagVdu6zl7yvTgh5vZfQPXRO7rPrW/AIiuO62T/xwPkDYtyWnve/uoLoubjIJLh4y1Who266PmIaFiGFOotlsdYJwEhF0hDETNUhAx3i6MwgKyC3bLaxVDcoGScqBbieMtDmylT3+G9QY7evZFTnCxvO7FvhiUVLtWbZ131jYYFDVVtotRoDneqs+dTVjFQjh2oi5fO9oJdHePwul7LTtTsN/MnhoMyQetlrZQ39HPPl1OrseOYgxVO7+cqKOpsajgBvObduD6ASpPoQO58lbd+R22NPz7Een8TUmF2blcC+UqI1IlanbrUie+I9UPAhiwoZ/DnN
#C9E91RsJePpDTgfmwBpnO10X9bLc4YPPMzyJXdoEdlvBIN3IApMyKQojX1lzFxV0zQ2IJd1ikkiz8Ca+s1D+qptdQhFurO/qePlymOOplPPswxxIHy3Diew1Ryj9lszaBxedKEQA4FznQuLFQOo6IFS+hgkWY3e9rUGjCOFkNKUPp6j7t17SMEw+YY+Swg3XNXzgwKDrO5xVl4M9NeNUv/azzHI+6ts9GLzoOqGuf3IdJVwt4we4FC1xHv+Vq+btHYkNA7h62TuCtV/xqqL9Ww7iv3/KM5RpqIera8S+u8zoZpgEOPRJihwCu4DylHwlkDLk8JaPXbmHM8+iSZbm6axAz+MP
#3w1G0O4NdD7x9i0P6be4JoSmgZ8NQJapGlhoUJD33f3L6PydyvT3vqH7uPpf+e/XI3Cnyy/f4Otv6pBU5viU0gZd6ugdTqoyyg6QfXBwIq/jNNRuaLBHC+QEj4GrzS7RXcO/s7PptNsnoB1Lai3I1uk2tj19jgDUpvwmJYFQ9C1OrbSrBaNz6r/lCX3w7l7PR3u/OxgMRM/Ym5dizxVds23ed6jlG2roErDcyZJ0PoBGH846Teqwc8UNxkLrxda4dmgi1GldOpIrjtdh8mAVaUsqI8XPbe+z2eAXeLTlMJmRFEH/lhoTOY1LMbhMkQlCSWapSQN8q66M8fCrgf9ulMUxAhif
#fDWZAN0zQGlNUuAD2XkSXivdwAP+9sz27k0zh+gCItF5A44VbhileuNyBxl9Qg4xGk99u1KNG5tif0bqgbE/3Zjjj/6bNy5GRQpR5rXE5LqYzMPkBhVamKyLOT7czWVS3Q+xKqClubuEd6zIjdoX13RfYliUtyGCp2n2CHUlNgw7CaEF10+TihPZCuw2OGmjv40uT8/cvAVz5//zFo/egGFeX+MGFLRNkBC919TcilsAKstY6kLBvs8ZSpcyqTtD+LaNM3QO7arOkOm7szPEb/zOkAX2kc6QBcnrDBlLbrV8iN/C5AiLu7v7LcOF328h/YGa1uWL8Vw61chCLUjcnmWLOSst
#pAcGBH2fl3weU4UjFIxUo2ECXqe/ZivwlgGPsmum4GlsBV6ztpulsHurcI9V2O7Wwz+5yLMcq3eTyZrZdCjoPkIe5th8rfo0VvxUAdE4AYqCnTj/so7i00yGw049H9ViuRpp//oJ8x/DanPUqzqBtdVdArDTzhBUcHtyNX2jW5FHx+zt6lJS5qI+FuapifrIBVgqlWNdDLI5u/OxXxZNWYnr+qicCfCPSwmnjwPWMOoHn8orS7Mrgzwg0Vryop5ebc6qGvytc2y/j7wqPz8gr8rPJq9q51O9cvXkCVV+flxCVZnRHRKq9i2U82iqt/Etr5d9ZfBfE/KgtQur5JpSruiR0U52
#VSp8kq0kGq8H8NSJiHvow+90p+BtCLQdPCJta2HJqVkqjzBvrXX1ojnTOwTfNL96MXbuFsard8q7hWuzolKbtYnZZy47pgZvYfcGHXfzaDIvazJKNeiflkekep2Fas5T/ZSUYzZYoh0uqKsfYdjNarnL+9HJ5LaJYnNliHWE2GRbQy6pde5ZsDxKbVycb1sszX21/aY6Y/F1E+iW9qoEYd1g6Xev93qKYjY+fSq+LsvKe3l/YHlBTXXj3l1eeousVAOUYMoHmjE3tMNdUof+fxOVFuVX+96p5+JYpwXK/38DcwV+JnPaSoLQiEuKqcTXly1YYO34tSwLf1XOgS7wpZ6PUFx1
#M7tR8SMtHhRtnbC5/PKfviO8gz9hZqr1bovLtfKgvlmoG90w25faIPwWDHpslvdH1yMor8zDKIVxQyjcdVNJZV2wnZxVQvGoKGXxyATsdnXelIA1clFL4NgTTpqg8t32o8rU5f8AUEsDBBQAAAAIAAAAnF1O/g1f3yIAAIazAAAfAAAAU2NyaXB0cy9HVUkvU2hvdy1NYWluV2luZG93LnBzMe09a3PbSI7f51d0Ob6RdDGVeO61lblcrWPHY+34VZY82a1MKkdLLYsbitSQVBztnP/7Aehusp+UFDvzulPNOLaIRqPRaDSARoP/+eQrBp/+8G/nF5fDwZD+ws9hweOKlyzO
#JmySlIs0XpWsmnE2j5OMvUmy/f0jfpPmccXukmyS3/W/EpiOXg8PrwaXo8HFeY1sWMVFJZqXaX7Hqjsef4jKCnpgPy15kUBH3aPB8GyPxWkaLUtesIPF4lOPTZOirFiZY9sVK5YZu5slKcc/a+yif5aU7GaZpNW31I/4slOy0zyesBkMIwWk4zxN+ViQMocfRb68ndWIrhcToCg6XBYFz6oREjlclRWfD5HSPjvJ7/hHwNLgZzyblHssycbpcpJktyxm0zhJlwWXdCZVjV3Rt0ft1bBjAC2rfLHgk3qYk5xlecXyZZUmHxFH/6sn//XVdJmNqyTP2HCW30VnMA1vBA0/UxfJ
#lHUjbLZbjotkUb04jbPbHvuZRnnHOtdZfIOMy1mKHLkesBQAlvEt73fYvZi8IRASiXHjiC+L/IazSPyj0F7CkGGkFhQ1bwdhL4Uc2B2IrqtiJQeCn4JXyyJj3UH2Mf/AtcEOeVkCD3oEeU8/p0kGQqO3tobxJtZm4YFD3GiYu9kyTWvwJ2wE8314OmBV/AFmPEcRupvxTJcjlJoSJydf8GyPVt14xscfSvbdMpHzDE9LznGioSGIDQhUzL67HjiENU1sWhSEJj06yP1XIAj/GVIJr0B6J5oSkKQjrbAwS5DTks1hfkCkQMbyBVtmVZLC12yc5iUv+41ygQkDeb9Z2bK8h8tm
#PGP5XSY60jXFAtlrLoWQfEhhUMM9jLMxT684LDpYzhMc8zROSyl6B5NJNFotQAwOypLPb9LVeTzn7LLgJaiBGDs6LuCbu7z4sKd/e5gXfE/0W76KS74ntEVfftU/zot5yf6HXSyr6Bx5LIiCxz/wgsh8yb7jVTSARiA7C15Uqx/idMlZ5+T707MXPw4vjkdvDq5e/3iWjIu8zKfVjxI3Ox/9KPWUxNVh8m+aJtETKNLyKC4+nOUTLvsCtXqtfStIesIi+AhV+deDs1P6U6D4FM9T2fQwzyrAD6slrmYeURqCxM5jFl3Fd0ZbaAciX43y6DQfx2nyDz75Kz6J6KeAio5WWTxP
#xle8zJfFmJcCA2xCE1gtL9lbydq/zlP8/4q+f/fihdimuurx4KI/rApYlDVAxu+61EWv59Ezu3dqEby15u4MGLRc9JHEGhfypytpatdAEqh/iILfVbBCxwInRSegFua8HjCLJC2KpsiYPWMuv9J2K4HrVOpyDd0bA52UPVy4r/JCMFU+6h/DPyjy3c5Z/bgjiN6tkirlr+LiVTz+cAvbZTbxNhw5YArBh3yavKoyb6vvxTMFOufZMgR6Jp4pUNIoIdhD+VDHe5SPl3O1cIM9GFB68yu+yAtYWrfBpjWE3uw0vy2DLfChDnxwAzt+EJqeKvBkjp3BwpomtyEuDEwY1ZR/Wt/0
#9SdvU1B9Fag8nOPlItT2ygJSjWf5nEsNchlnPPU2PrGA6ukW331XJH7xO2ye1xyNP8lv3yQT0Fcv2f6/P3/efy4XQga6OU6l4prFcidslkf/9XQKlqJkd5ZUSZyeU5uz+FON8V81jN6tVS6+4O6sL06phU/IVoXNUxitE8Y/jfkCBRJsB2E0oEEeV6Bu0RZFVaMp7ObZ66LIixNp+boabkQtQVf2j+om16rT16rP1x+BgxLJu0bBLWLYEbu7sBUCr/ZAqnr1ozdFgmopLjI0iHeu3XGAvYx2ywu2293l/bqr/pkwHno7IVxgZY0/gAqPx9xpTM9G+EhrDxAnsndgdlUsuaa2
#N2EIbjFiW22+64PB8N7lVDfA+p4xu3Lqx2CUg40x4yns+qU2fUvS6gLqUAC9BCNeKvtGuOQzS8uzqNHghrKPXAXt1e3RubsufGtFcHA3XizS1UCsDvkctneiGPe5hlwJQ08dmgfe5RVYdfc6n+QKh836NskCjDJAnL41zWGqGUBhKhBHoxiU6JorLxO5y3jo8QE6VNl60KM+71vEiuOiBfscLSFNtqTaRPEdkpUgGY8WWbdZ21+H5lWHcOVUrCwp7UZf0PQQVsut3YtnDt3HHn7ZDjt5YCVsPAvQkeAxH+bpcp65JlCQQHQvagr9o/M2RHuWHAFndOiNK4X/ankDnvdlvlgu
#WITekudBf1BegOfX02xIfc/QIU/yIvkHMCROL6bTklfsKWxE27eK9Fb3Bm+kTKHV8exmWVUgoQGJksYdMeMwTcYfgH3CyQd/BqzQknXRcxguF2hQnCbZh+si7WFHOiubfRyURgU9lGQ3GFiRO4afJwCdpVNPkzQmdSTNtqAekmB9qnCk/csU9g40/kYgiZwMMQm2YTvPHotwRZ6W/csimYPsfgQvuIZHSx72l1c5cHje3oeQDnMP0wdq2K0ts7Ezq6pF+eLZs9ukmi1v+uN8/uwqXsySgj/TY3rP7pIPyU49T4YF/Bjok7IEV3zHHATaw/7pSuHJcZ4Kr2W4SJNK+KDwE7fm
#WuCP+DRephUgwsfGYhyBWSod1wabvdys0YCpnIIpW/T5J77DooPilph8mpSVjsVaRfjhaclt3BTpEBbOq/wTU7+LFQKGS1amwjmJvucr1jmt8Z/n1TFuzrJBh0UYWIgroKdkf+7q4+nJjb4NKQoUAXUA+pVY3p2L7wHtYIy/DrIpoUcPKKAgGnfFFAYcIn19BPtGDori4i5DQ8Rem8p7M1orbSB9ZltJCFDYAbJbBA5HdnCF2KrsYLEAgwRDv8iLBW2g8CfOpm58wbZXhp0TQFLjMLyTPMPNsqwoqgVQJc6vD8OFB1AhwagsjA2/HWSTBDaW3O+jn3oAFZJYIxF3taXf+zxw
#wGovjeIWCBXy7050CLPZERezAljbW5uAJhKgbTBpb65AVMMSFNMBWNx3FLfztRvqEE4zjZz21hqgg4SIam9OIKrhAgOJVRka6WX92Gog7IiWJgRgNpJ6EUWmpaUGZTY/jcvquuT+0V0aIKrh30tYI5Ke4IL6iwVkjZR41jZSAmgiQjwudMEOR4dcwDraRZbkZfvUjCwgb+PwNI0cMO9kCbB28bBB/dO2CSYH1kQF5svHeLzaBJMNaiI6GGyCQ4PyMjcsGSMHrGPuBOfxx+RWbImeDaCKb6TJFgyPjmoQbWQfk3zZNib1XDXJwLALgZ+LZwoUD0NrUT3M5ze5t9W1A+ZFsE7V
#XQeA660Oj54QKLyqLwwQp2EGQCMcYmiP9ADqQ9G+Jkt6puxC/2D84DbCH8AJnpBUKKusDZ8DrW2/V3yef4zT4Thf8PBsHXgAA0jWzdhBEDyAcCitoA2QSdDQ8ERgDLmy0SAb8ABC4Xhtiq+BtpY46QBWgpYfz7yLnA5s6XFICEcGiKGDxLfrRG/kBfUgajmMGdlQpi4cjkEHpT8k/K6tvQFmIghG00f1Y9UALXs5f+kK5iFN1FZxiKfUITaub2bu3mnavjsc2lDWzB9xcNhW5It75h3VML8TsZpgF1cWkCJwUqPGcaxCzY8cMP38g/zLoG2rAeiN5CaP0YK2piZYx446F5yJ
#k59n4uxI44t1IuR1wc1jU/yIM6JINFsW0ss0Hb5IP2oWPql1/gwu6EHtdGn+V3SdyF32DL6kSI9y+dwnkbv5effNyLe3+Lcmj08/xtC+xQTrfELwhI0NnmBqB5/QecX71sMO/DhRAouha4IG+sHdMfUbChr4SFkXPXCxt8UR6Ayko6c/mDytowHWYeaG8ieON/+o8gewGXn4NEpwveqTBNd3Dw3BA+kLEEQ+YyRgy9iwypYI2Rg2vG7MtBk6G3L0W40pwuanUH6II/fIVXUsPl+knBhrSJXYHmsTvy/645NBNuG4x/2LAy0paPwKsRTcyHTUeA56F273Ur1rB46v+G2SiVyn
#7ianluCD5aCZVjJnhU/22NuY2PbOHW6tdsRxAdKJhlVNqrNtrlNCAs8PTaNOz+n0vudTDI1yMH/bQPWKaf0VVa+ebvH4qtfF/hiqV1oHMmWD3VDORmMZ0CGWnfTRM9OczIde3Y0fV3/r7YEAMF0wto9zYGSQyEVkToaDSKdUIhMnbcZ3/StYRyWQchavTuKP6siPRfwnETa2zwPUpz0x2J9q5SVxAzta0L0esD8Qv25CP36uUD3Ko9JR3kI+i1Bn6ADNoVMLcwizqYQ9x6/2597VDAFtgB+fHsCPpQsseRaabztlgJ8HKgRDjB9fI3jQf55KMNl8byQrSgUxpI05SvlH2EVF
#Mm6iUgckTbU34aRBYWhRbaMksTfCW6yzjlWTQakdbTQ5ujqITLnWfJ0AXMFT2vgA1VFcxd7+SHABm4wW+jEpIE28A5BDUtCYeQDPO3TQ4Dw/KMdiBMZRroIggw3d/TPaxrGfP3d7LSDKKon2DaAmrq74XeNq9LpldeNNAccSH5Sv6dZAkzFtCQblGrO/DC/OowmfJhlAgrnFZAC/kYopSGoMS7crw8CYAdaVFnxtu5XHRT5H2nvGHjNuZOac30UXN38HUWKhg3alHt32fZW//FIFo/s4SR7AQYlGFRfK76Wl/hqwYbVK9UBhnXv7tqNxH2ghwM47D4pRnqejZCETrN1F3ti1
#tIAQvEoWjv7QhtPzEcorSit3bMeDZZXPZc5A/avMRE94CeYjolSp6XvM3xHlzxeJyKLBvf8Vn4E1nBcsqne1mhij1Rmf32By2iBbLCs5sc18y8eUmn+eVzUdLKJzPnVWgIdqJbBEZM4rEsXXDTPsAykQFBBd2F/RZOnWnXrN0tZ19fSlNjgP80MWkZ4hZGkiXIvyBoy5/8nBwcBILGcJJpY0TDBhiQIj/V5k0mG2l6JfGgDNNCFO080WNyxqQQw5m6SPjpO0gvn8WaWHjnusC+I5lrOBzH2DV1fUIv5ZH1GE2Xewa4CX+h62IViuS7xscFux5+y+D+sDVj8mACwLzA4QNMtR
#tu9eePiPx7RutuUTzX8UA0ElzUDR5TABN819FxlMnpP9kWL+RyIycTN+x0S+sHYcLLavZrq9nfj5+N8G8yPj3No+6I5859KBY+3IPIS2z611ru2iutH3Mifrd0xPGgWgi7LWksxSCRvIa7P3ROMCm/HQ4xV6kmy8e7GkYSMCTF3f9PV1M7UeCQPtV99RokUiE+Vg29tsP6wXIIhVrc+18/g9+0zX2CI3UsBmR55BiPX9gsluQeZVvkxj3DmEedXbtqrtEVTVQ9UU6Chlo75aKQ7UfhVGjhx9YznRdDahMU0mTja88yUoeNn34LFYJDemqk2yWCEi70aqSJGzrh+bGClBRPBZ
#viz5KZ9Wws+4XoikWVNvCAu4zuLyZQhtgUw/1rRwqmygLbCJRBybHXT9DfmrDd6X2iUmTfjegL5JotbyU2kPcBxr/zz6ssICSWWRL/krkDsWWReA3FtDio/BQV5n4z/GMG1zQCnkhUjKtvSbyMohDmDarZHYvU3AuW4k8kqPwH4F/mRi282SubT0RTaLmfUUHWS34Fzs/+m5Wrh++ihZUqfvs7t63qjjJjVNCzK99CkST85TK9s2DxJtNA5PUlCAcQE6P4994W41JtqpZOtYqXZhkshJUs6Tku575cuqTCacjXGX8F/muBQhetJ9R0C2njqdlCiqiFRlkBsyJBLLdXCZQaW3
#8DDPatcUH7D6o2imemKhNmwB03jwYaEADuDi1hDIkZMg7gOglPhy8ZHSvV3jQ/ZnD9vu0sMDvePQ42D3mnNZjJHJ7/sXRXKLN4nF3RxAXDr3CY74Am/cZeOV8KDemcNoyAWkjs2d4ImiTCEwlvhBNqZg4sW0KxpGoFdV17KjFy+u+BRcNwB9/dMSpLer4dgTHdrdGckcnvXwmf3amFTvrnvdIoySF73GBzUkWw94edB6pUVhrodNyIOLx9eFdTKurfEjjmHsj6AznWtGHvK3GRbhCFK53RgsZTbKb1Eril22sYltVaYJo/f6h38ggt2t2iy0kYUa+be1IF1tbBHUrdeca/aJ
#dgTeWw4UqSArSr/X0J7vdqABGHcJNsl1O/AAqvwjo2viIiY4uPfldkWEBR9iH0Yr/LIP/u28qwU3fdT1f0jK5CZJk2oFSFCu35ZUDQK0yKDEkN5F8WaWVHy4gDZdtxf0qlmHsKTou8gQA+uA45DGC8xv11V348WPaStIMs34qwOMth6m9SYaRImr4p1I9jvfqZ5A0DeqMjglLPgkifuvimU5o1guhZcXdGMqdPijb0trzyTCYNq5hKFm2qejEYGef6t8wr7nfMH4p6TEkAKbJbezFP4HQx5YX66ysairg7FsNha5B2YxKCz7xAGzDNT3f+mplNaCmDxNWjHSUMudd76BGHm7
#pekUw6oUikcdbXyjiW7Hc8aK2OiyioZrFN9qeOCv/igXtVTwLtZadOigO8RpXrtJox6abMeNCMXlPU2+GnboQkPmgx+WIp4bQdI4LFF0iKJBi8EMeaXOfWpDxTlnaQRB/IK3PuuV2xyvdAQxJ0qsQevUV7uc7kPrU5xHqBJA+id0sm4b3wHMekA+FM/1q4HnG8Dy8u3zd1+UmwdoP3EfT5EiPZUatzZ5tdRIso5ei6Rin4uvc09r0diFVjxUFezxiZfoNBrlWBhqMD3PK6kaWGTQY/WF0G3cFcUO4oSSGPwjCFqizjb+PV9ZrqYqCUKzJ6fGrAxC/OF9PNlEhWfPK50C4lOY
#0NdZpdj3ePIIXGgR1C8rfSG5C6+awEIUj5+y/R77pzW8+Y2z5FdYkL/Yamtj6lbrkNjhr2LjLlPjAozXE3CvjogKGPRFoIyFp434A1NDTjhOZWAVOvdc+nWlFjeNFZyrjJelrNn2fI/Bf/v/Af/0rNHix3f295De7D5MT/AzPBirndeH8d8n2taL8fS0pR9DR1ciNnvSmNTBrMZHsOR3qa6rsLqcGpXjPH0eqPKFxzfP9XuFqsF+S4N9X4NvWhp842tAFWXQ+SH69kSv4p9vfIkN70UgjkJyfp9RHEahpyHR2+tHg42LiQYZdEjqNUsNWn0SsURqjwTgVUCzrRVV2SL2eN1S
#ySwBTHUyBMdq7A3l3rZ4YN7dTdBm/JbBv1FamfjExobPnj5ty3ZVjcTxf9P+7W7yLtyI8juOVZHDJkbf1sMor9dMLcrBRmJuJGmf7/3bKF1PRvahct50X85whNpxe5jSmgq8hjfjwI0H/eN6gOufoHbbnLOW4EtGiYyaNPnAWeef35/GNzxVly7XMGk3RWCp93UyhKwLx1f/hlR0o5R3dlqGJrk5v8lF6E7En9H8C60Nc1xK6LHFuzUSJ3t5p1Nstq9pdtSa7xNw3Rt2uS55M1QahWitCJNWUynw1F9r/JEdOciDTrzB5t+OoLfrD41OY641ItbK7I1jn1vCq49ok+W0CYfX
#4fC5DZ/JQ/x4bMStqGrzZh5AlofDfjfLM0nbxYjURzsbxIymxvailW6aYp7p31Ylb36nw448aaTox6rDh4VUNnbwfL0JN08nTHPemnv07Q4Z3iRhY3WdB3OM8D6PKG5esibh2bh4tf4KkJEmv8GNISNvyWDRo14OalJkGhrwPide15BIN7gHtdFdqc2uiTaT09uaX1oK1KNxzDUsf/MsM1NFD6sifXrMPvDVTY6ORjnLi2q8rPzpKV84VHhMKsFgpxOhquGJXmgEjE2mCSU63qBC8TdQUNAQIwWSUseaEFGS0KVhpH9f6jM9jBo65mlc+eN8vCy7rm5viQeJudL/qo3jVgK/
#0RVuO4lWvOHBRHo1plamSSYNuJmp9lsgmjZiObkZ+A+7pK3y47V6T968gJNkwuvL1IP5HI9hK26Kdngy/IG0ALjkhPoEGBGKbckqVOEc7jCV4HsYj3GbrCPybN9ZIkFUT58+YARSWKhiUJN5PRalCpqS2o52EzHP+isnlifFJVQM68sUfAj2Fqzg1VhP5V1SUaDIM1aD3fa8PPetcLPIlxmP1EKIbsNgOa2+dI933Fu2LVWlrJ5VPHMtiqYy1Ba022S4vHNOMvHzJa91Z7z9Wvd26EI+bduF6/2txSM8SV9WOLaY2qB4bCxgvwXhWHfnf2vh8Ic726Tjm9+R8ngM+fidqY9f
#WUI05/7/SxeFHazfpuvnySwtxIBZiSN2jCyv/G9mZrUw+iETvOGE1dRQrNkw2Fzv4EvZff4apC3lSbdhjHWj3ZpaIpWpnhi+coAZwSgv2S0H4euPh70Ivcl2LRVf1+3d7bkCG+P16Px7W4B/837C/3ERl7hBuMWbPej9sqIYgF4GM8PSAgTbWAAguHFhXoKv7zp1/6jsdJfhR0995JoP7Yu93azznsytabMm2OVBGKipltGwFDeP4zTFExdVpKmlm+C7PDyMWlPXzaShrYKTLG8VrOEks2wsK60hXD3X3oKmLxKsISuuP7pX1/XatcFokVgTX7cuJDMdqJ7vloKLzTuK2kJD
#1oKnsahb/FQlyjsks2Tu2lIG5huFg5cJt+eD2dt25z40mIcZ8npe1kSwpMRSNwApSzThX8f4OutoCj+N179KHqr3MR2r5xH/tKCJVK+63dnvP98xR6p3Zo8JR7GKFNpRXldd9bwotZRQRLQ5hGi5eR1XH0P0+Tfqk4Uyjv0VygJVRTzq6ssXsnj9aZwu8TVpXgHYqPZpaCk2aH7BGqa/WO1St2apU0cTe2OyJUuTTL/laNOy7uzA5jYtctEabxNTVxuVXgg4dOmqptTRjm6180dU++sOShopKqUEHufFXVxMjjl4/QUX5a+0WnAdKU5oqwujqux/xzNeJOP+SVzOQIsoG6XT
#nA2KhDgsBBwXlHxyUUzw+vXgNssLfhiXXLtS/IRcYGkpsQjcX+qKKQqpbohL+IEoBaXfmPs1bprVyt9rbRnEPhUJm+qiFlbtCsZ3wsM1v/Elx97Dt0LBqK+j6yz5aakXsJvFpR4IEnciNMTGDRBbZ4fgPIwVIkwFQ4o5kFHGU95Yy5hVpg3GHJpZEzQg54JHTWiR1a9id8OO24U8PqOgvRr0mgzuhiKviW5WXO3o8aG7uGRjei0bnv3e8HEM5rysoiYXixlKSvD6JpnBfTewKrhpiaBpKUzobggMFffCDnEJp6/stIERgCUnLPp7Dsuxs2flU7lN5VQIBnWMyfXtqk+kvp2I
#l9zLxB+PSqAHB0LaqRQYyok0KUbNM+fcOpCS0LToS6R00ZSI8ea1miM1ENTK11UglFr2skVdU41FJXB+rG4CAWaiJVlrbkNtygEPiOzybXsv7zzGmLubOYpH3kMLDk/qF+Dtc/POWkOYDuMkqG35asjzXG7cSjHVryFa4206Dbd+DyR+rCWpW4+y3PYlLKOmpl3LW+INwI6V/uNFZpT1Nh6Fdzlr/R7Caqu4TkEnMBhRLVyUWF4zHB+oOyAvQi2j0Q+x8ciGH5KFSYp3ZA/JFpCa/yQvK7ajgEVEbQ7OzguV5ii+6u6SJOJeRBfVe3auu++AeV0Puy0RZHnHylPN22TVtaBu
#LZ4W5eM7/VxHuvRNxVeLIkd3mnXBmFsUfLGWaAm3/rxtGH/kte9sLc+4qF7L99quXaEeWP1WVDnLl+nEAkRkoX6axet52ki5NhB6oyxuV+BJoylmlWAXrpFNgZ8wxzmVL5r1uUcieFKXiavq+p6fVcGzLgjklPF0n9ivT9zzvDnxCxT/FNUrD2Afl0O361ZqL90KB8p+4YPsB8e91G/aBchaHYZL021Vy+7efhEXQVCpSfFOda1yPoxmYJTVp6L9vgq8HB9c8XFeaIaT/TIqajxZUiXa764HVsl+0qMantZXIlio6RYgrApwFVrQENQIgTRM29o6HoaE3qLQPpi1b1hxO9r+
#fQr1orpaZli9bywdnxTmnAxSqUbAzy0SkBhYqZxNYWLKGUhot+S8DgBOQeM3EefLIr/hPVlkeixfXiTfr4CypMuI+64VoIfYQsRMoCXtS0TKHn6XYQb3HUtgY8pSfPU5wi3NrMp5POEsrhgW4bSQd+Msr0+R99Q2Bb/8bTh6fdaDUZYsTjHEt2JoOkLfO9SheRFih+XTad/AveWLVwzlgD0YOqGuyrWJmsJ6o5+npQwqHnJNwBmAFVFI5SYy1MPfm8Ts0TyYbBixB07QOopTBDQJ+NKHBV5fj4gXkSkZR9G+wTdIGOyIjL+8LDO70crc6gpe1ItyJ80ake8E4tQ3TX5KTMlB
#O54XOhkyzEfycVLnw7csgo23Kt8ZxJokbPz4XsjzdXgn231v4aj1JbIh5V7FgwaDUC90c7RkNxyNLwKle1ngkIKzAoqnzPHLFZvkDNe5qAAmtDBSlEn1We+D3DicN3SoejMAk+tfOAxEgGny+M7yycTx+FZGkrw3z3/c5C/SxbOXYTxvn5sX2UWE2Gq/0YVfhAwUmTPRaW9Q8e+heO6qpWC+SaqZqAJu7tSGS7jem3mC4eOMFcuMrA/YTMTGQlsX29FnCLYQkQsD40YRmPMY20yXaV9Dh+cOuNlNQVuILVHW+yVZUz5albMdkRxFmBsEu0kpWIoB6bdDDlxKqlUfLPdsnCzi
#VHF6MAGyxAkWjFiS2e31RWYpva2EwnHDaD/6t2j/T3a4oO7mjytQm+fX2i3dVxO1xQnXBTqMRAM7oPV4HnMd1go7x+oYWQUNxZV3WF1diu6oVrKvjpuqs9a79jOspV2Q0b9asGwdl6wYmI9J7XG2II8CzTZhkZ5K4CF8R5rNO/4kyDXS+83aFq1Eqt/qy4ItdJI2/Cwi9x9CJDUJxuvo+MGgGbWEInYDJJvN4e8t4fM3mlzulrcWKR6tL3wGu3JJwyErQ1gil3mZGAPGD2YGHImTNiKySRyyrXf4W3kcu83vQQu6BK27yLNSVK2jglBtxvfXQVPTNLefsBHYIOALizdLTXIu
#jJcJFXvHutnkHyt/Haxc9MHRgInTHFwHtGbQivEEGExv+nf7Cg+bX6e80ur6Svuf3c3Q6wxwQkZZvmUJ3uwGqBhfFrxM8TDaCWgATdJ5EJxXxXBwClbggKQ5bRJgdiUpdpgU8q2YGOm44WCsysiGzf9gaMedgVeiE1nhsBSFx0josd7EnmdfVa4kMKzTAwBot6Qq9JE8/PUEjr6ET2eF0uMbxUw74Knlmq25KbJF7qcofqgi9/JFXE2fv1bQxAqBaB75WYzvf/zzz/cGnHFC0AaoHxi0wcnzgzaQLxRa0V5SYB+IGBVM/CBbvUBRf0tr+C2Kj/1mxNTmftT82j7vm7zFUGOf
#c2zk4Z8D8wdhYGBBbMlB+3jNw0Ab5A/CP7+e2JJ9+iGkyznt6R+EaY7S3Oy1oxRgQoHFWKY83lCvhrxZqQjT46zu1hCK/w2PDWVNlLUbU1K7WYLK3RdaSHrcN93+Pt5e69k4W19ju05+8Kd1KcC/OVslc62Z2E4mUvneQzbBN6XXEmB6YC1vVm/e433EYeRp/R5vy2F4IV8VFNXfUIVYWZlO2pYyAKNQvNDflEY/bfPUOpo+BgJwyeW43tTISvKsXsCM7HhYQNXZlNldG4rTQrxuY5O7CscIK0tJ9xzf1nnJnMBNURVMcDQjDvbLn5C6rnPzYJfeZDJK5pRwswmNBGvS2ODo
#D7DePqbkAjL8ZriIM6ytRUYfSPSk7H7jtqJLwLTg60jDsspHCKDKGbq+5b2Lh+6WdWs7fjCFhRZX8A9mTWEsn4vYzB76xcl01RwTkR+XNW97uUtAlsCdwtNqR4/5olmiIzOe9YvfXtkiH0LQi/GbTZM+mxabZntaaVaamgrkO5Cq2EgKgR+Xy3JGC6Yr1kFPLuwpXr5IDZ1jiEi+0G5RbNiXDFppEynSw99fZ6Ke2KROFOnuTmoo8mzlAav/Ndfi1gq9kKunbQTa16E3pNFPdReTtPj9V/8LUEsDBBQAAAAIAAAAnF1ARjim1wgAAMghAAAfAAAAU2NyaXB0cy9HVUkvU2hv
#dy1NZXNzYWdlQm94LnBzMe1ZbW/bRhL+rl+xiFVIAkQiTov24taHk1/iCrEt11LqFIFRrMiVTIjiqtyVbV3O//1m9oVcrihFid37dAJsUeTsvO7MPLP8Za9B4BMO/7gcXA37Q/ULP8M7/iAIJfKOzVlMbpIsxhv7+4GQq5SROROCThkZ88ewoXmcnA6Pr/tXo/7gsmDzjqapIGMazYjkwG6R0iQjGZXJPSMXmscRfyTJBCVZaXFCUz5tCcIfMiIiuEnJhCbASfKCdcojmib/ZqRNQUBMvjvvXZ4dfEfmNJ+xnICYkn/4SOdpl2Rcgg7zRIgkmxK6WAQPSQxSc5qJFHTiWadb
#8Beo7zjnM1boENGsJYmkM0ZiVI3ds3xFWJ7z3OiMYtEQ4E2oJDyLmHXP4MPo6sPI8fBKSDYPhzIHZUIyyBjhE9IavG91SeuYwsoUr/5gAr5AQOuSw8WcyugOtUcpixwsBH+Nl1LyrOAMOoy5vFv3KKFZrO6aAEwgOhibsLH3z8ZkmUXoAhX6wInNZ8V4QXM6J+1CyKcrvMEky9sXwJZKnq8OmzJfss5tSSSUdbdNw6707hf4gGailtEokbD7Dskr2JH7+ydsnHIqX307399hD8FDNmSybXw/eF/xPri9TpEj5XPQRK16GfmXPGMotZ9NeD5XGxJ/DpdRBP7DyxuaZyAeL09x
#2+HFb0smFGmdmv1IK6lZf7OaZrOaMmC+b5uDhwxS7ZA0s2Wafjv3JJO3zZskhj17SF53G1vD46dGa0OATtiELlN5zQT8V487jUK5XhwHo9WCkaAHGTQfp6tL0JNcQUKxTCrPv0PNH3g+67p3j3nOusYNR1Qw8h8yWMrgEuwvuTeXgokTqEMXPMbNesZk0FssPjh3S+I9coIOmidYAJQ/HxR7EhBgAznO76FIxUT5WlUCTNuips6xoJ596JtVWr7io7UE8VBc2zpUHfKZmKA9EQZRwN8iypOFPDhbJmbFk6scVgPCodCldIWcKiqyx0RIYWQaGrMbKjdvqOilOaPx6vdEJGOV
#wXobKDKloKNzx9Qc/EiosOUvX5KzKHwHXxjFdgscTNOBpmp1Kou1KP2o4zH+ksbFwlDdS9JErkjA/iItQ+PJsvIC7DsbGddp4QcxPEnEAis/y8N+dg89qf2Jqmp9+5nUaXVY6kSe1rV6atT/Kq8ilAa7Q9+p7IhzDt32Y+/inExyPieTJNVRbGKTNbv9mGcSUoYEVxSS2m6xsqkMdUMNrqnesdUoW07ABUyTIx6cm2Yff8QngfqvqBz1jMoFlz0yWmuAMVuwLAZgodu07usGaFQBhCCQ9Ty9V825j/AE+jk2fIf/GOI4ExaAGOBBY8xWyEzf2l3wByQ9CnJkZCgTdKHAA/DP
#XSKI7dSdbrUUbIZXOUQBuADrDHATSnckKLxi9g1wEZjwNPNwDRgPosJi2U2eSBaYdkReIc7Di1IVo4SDE7teLBDRaU9ZKHdAmu3mn+HpY8QWaGBoTOi8ajj6/oo+szVgzKBVMqW0RUUW1ZA2z9KVhpbgNSP1gQpFBf1QxxSXghqJLNPELRIkQND0dSm8XrNeIqGPeZrSBeC9tZSupnM1dfXzMrV0XAr0Ih4SpG4bPONbUoIhYOijgHKD6cW3BweW3FPJ4KjdeChaj0Gsm/muStSWNGO6QUSF4fh7zWyLs7YK7M/hG+TZLPBs1gBtJw6K1F9f4LqdWFhqn4uLJXdi5CzweVkg
#+kw+uwTTckHcunUnG5hnYU4F9XW2itA0IKO6qERGOyz11DM6GUaHWzjAWkRW7WIyInq06VYztOvu2q5nc1kEciaXeVZiX1cNp0M2sWgpwG4V+zhP8e9a3QedjoFCQi0yj/sDM58WBBkDnbHxdjp1jXsupgXsXDMe+uNyEWLvLtghlmgbtTqOppMkgypeYa2JwmPoX6zt0lqgyqQBp9BRKigVNkYiXaz6lXizMCos5h1n8deBJxgDwKxoKSRApwc18oA2YsGiZJKwuFRPj0PBVJLXnVoPh3Zg0qSbRKmeq7DMMofkVc/AVYFmMsKn1/YhCYzHnDgGlVmmMtm4wgD0ERhCWAr8
#MjsSSNzRI/aIqeAoXgL1kSUwyLlp4MK2NRcliV2VQHJsW9I3zy29Pi/Z30SuU2+/Sv1mO/UbS61sPqL5VpPheavjb161Uh3RGC94TgytiYrFmr+KxxfOasMegPQkmS4BKKGr1M2N/c/vGNVcsK620j5FdzS/ff14+vaHHzdQvgOANs35Egxb84ndejpGjmQAOzz35qmSZf2kU5OJTsva0Y6fvj99th1G6EvZ4ICRXY046j3bCCP1pYwo0NCOJvS+f/tsE5TMlzLAhWM72vCPtz892wYr9oXMKLDXTozKkcNj9VRfXXSphD5CoL/lqu2gMJhJdWOBSXtEp3imtYC5flUtROsT
#CJ74+Zqa2h3aEwZ93jByR+j3bEVaJdQazFr1LHpx/OdxmkSz9mc3BqihPtb92b1tgIc/e9n28GXPaWddJ9M7GcC4O82I4Kn1GRmvyJzjaQNiFUAwEU+X84zsV5b7kAqdkPNUhGd5EiOkZPJYrWtbI7tkv1O3m5257m/y75uvYGF0+V+EaTs3o8gzAr+thNgp+Lkex4Pv57ocFPkWd6PoF/Q3aPHyvnaKU+1MWIJpQLNDBqUvLs5DvFkwgNL1r7bzzgFfNjQ8tfbDvijHUH1U5HH2l7ypLNlMbcp1oZ6yx6NWh/oWpJbH+hbkOtNp6WcVFb1XrlkGcxWLMT54cI/6VMRCs4J5
#pQyKmcH3iH4XNwasG+cQTnwZwe9Z5UWERcNK4AUHzc/ZxPA9gSGqXTvZnAC7C2Blx7wKVP4VEDKIPRURXTAyY+rQMsJ906gxEna9J0e9yGw3hTIbRmrmnfuxEDNFHetrGS3/dEiRmZAoOqhBte8S6opVhcpGa4eldSWyeqyynkZ+XlRHDjzndd4LmzME07LV0T6I3jrkh8jjRLGA7eG9Cds0yHsHuHQiWXHKrMIo/n9w68WtDJsJUnV7NJ4a/wVQSwMEFAAAAAgAAACcXeS5y5M/EAAAIU8AACgAAABTY3JpcHRzL0dVSS9TaG93LVJlc3RvcmVCYWNrdXBEaWFsb2cucHMx
#3Rxrb9s48nt+BZEGtX2I1G0P9yXbFHXz2BqbhxG7mz10iwVj07E2suQT5bjebP77DR+S+JTkNF0cTkBiWxoOh8PhvDjU2xc7CK5w9O+Ly+FoMOK/2HUc0WWMNxTlc4KuCM3TjKAPeHK3WqJ19CfOpmga4Ti9DXcEhuOT0dHVYDgeXF6USIYZoSTJKcJokU5xXLTM5zhHMckF9hUlGZrM05QShJMpymRvJIKnGcIluozcRjTPNuhG0JHCQzTKcZajc5Ks0DJKEjIN8HJJJUgIpOerLKk66lBU4qMkJpM8ShN0H2G0t46SaboOx7gc07B/1T8/GZ9coct1QrKy4eWStYLxLHEG
#40PXw1N0zVuzPmB8KZqnNIdOIypHLpmFjskMr2I28pTRVNEyB1RTtEcnWbTMD35aRRLhek4SlKQ5oqvlMo7ItCDu8tN4+GlczdhHTOc5vokrnMXYcfUMTQnr4SZKblWWAPejCQnRMKU0YmBAzpLQgxIVKmTgqpgDFKD3D+wujOawYzzt/Chl5fBtkmYLHEd/kqm48w492lgDPot8El1oq8eAuPw+mqRLcviWso93PypIndcnSs5xssKxIOM0iqHtTZrG7wpa2a0hzueHb5fw/y8YB3BJJ/cIJxMSxzBR8tKoLZ920CPqzrJ0gS7IOpCDOOYSANTnpLfz4t3ObJUI4RvN0xJI
#UCJA0QPvGWQML7olEZ9HG5qTRSjEg8rPL3tcQtEh2ktWccyhe0JQ+tNpMN4sCQr6lJLFTby5wAtSrE3MSDiFHsg6ze721btHQM++7OYDhsX5F7pc5cEFw88x74H00GOc3Z2nUwJd/0TyoL9cflLuCriU0Sbl+RBFM9QV5PbQA5KEPyISQxcPjhXwKHtL70kGKkkbY3HzGtN+nBE83fwSCQkGqBkGlByMd6lQ0ZO8ZRcT5gdNetSelEbhKXww3nU752xNXwqoTk9rLLoSj3oG4iaKy4YhvxfFUb5BAfkP6kgYo6+iv4DpBy9iFxXmtIRM3+N8Ago3HCT36R3pfsZcPL88IBdV
#hxVN6NGm6nHH/av6NmG9wXyLO3KOX6AT6GoDehP0E19AQBABTZWlq9s5XylibXR7iEagRaOERiB7aQJ/qxzkCGbz1SwC3RxvQjQGDSdpl+jXGNSh4A5aYGh5L5mPbwBwn9sfYCbvfw6YoYcc4VscJWiV5FGsk5AJBbuPaCrxYzTDUbzKmCXbrDnx0JQCXxcYxSmeAuJ9NEmTPEuZOcz4bzBk5J4ZEmnh+PJD63QVT1HKjOA6koL8Aswmvidcd/PpQ8JqoSUBNZsAjngDtmaxYHbClu49QQnTcky45VLTdI+QhxGHK9tVQqYgCIBsfrM7BgQBv6c875lyx2ZxjQqdXhhxSb9k
#0Qx0MLCHDZxhviFolq6SadhRJKgazVe8iKXeOQKWMg5aZKDgCq+tJgAOcpGP0+AsnQjz9Ct7EvD/HErph8kLV66F8v11EbO/K37/y8HBEUDksGTk48FlOOLWowRIyLrLsfZ6dYpnXehIU8ufgz4Fd4ZRV+I8A3HqStp6jhUml4HZh2gQHsXgb3V7Lr7WaUs34QrxYWmIFAwebcAuXQ8YlNg9jWCuBU5Y3AtwOGi6yiawTgPJu4KHgWacNFNVq42qWc+jPIZFwceyNi3AWD5UNLJoMCZfc38L9lRtMmGz8CFPnC2O5EO1AVs1PvgP4pkKvsyiBc42fa7Kfe2GBpBGIPfLC7/O
#S6kJZaMo3bZ6HCqYikQGBWz6xviGOjFc6TBqc1qgHTDNOwRNGTtRjGw4Jxruex6li5u0Hk0F50TTX+WpULtHczK5q8dlAKsII0btIJnVjGyggaiNmYW8j8ja3/ZShXA1PQX1B0aPjmQ8VYfEgHWhG60WTCC9S+nShjPXiHDnvRg+aCB2Y6HQpw3tFSgbxRhntyRvwFABqQhmkkUDMAH0SDoLLiSnDkB91WARNI4ICyNgdXgWjgnmROIXkCsNxNnYRWo9rqbBJWlyRZgVZw5c/QAvnKBeZP6BXlhgXiStB3zR1MrbxXV0F51FiVtvXLggOz2HgQshRPz9PAUTeUZm+YdVnqfJ
#MVjv7kOJ9jjDt+ewPMHpVbx9JWUCJLhj3RpTEg6oTIewAeTZiuxoOjJnMRHE19c8azTKyZKFHSOetWERLUsG8B9kWmIVTqUMEavnlVnRQv0CULP7sCB1/c20JkAaflQEYVYMsW5GORAP3xz2ISxIYDPKOcUDuqKtEdHt8WzGLzhekSJSNvphMXPVuoqbO0erjCWj2P2O4WPtUaEoOQKpkXy4mTM9znBCYxGFBD+TTem0V3xREDqI2R6JQb1Gvgiz0Ofh6GgFGBaXN38AR7+8t33QYiYUNlowQuU2ABkWyOSfN7pV5BcCRd2bGEmJNuRIt1ah7LKWgwz4Is0Lyeq4ECq2qRVO
#Cf8pwfcQwbJcoYHWYZyNhMBRGsd4SS2CNAejZRuHw+ZJP5jRjeYDVqsvmZKv0OxN82SV3oVzvkQ67rPIDn7Z0/VJb8exmqX6eOnRLK7Jq9wCde5Os4gk03ijKzspz4H8rPoMxZ3mWWwjHuai7aDglGV28352S9H7rtKtgrrXRtRHYO1l+kBG74aSDs4InhmcnWgOWjvJvkvAqOny4glldexdhp6pb6AkykmGYzeZJ1mWZn2Z1M3TZS88wzS/zqDNOFqQcJyKrEC3s4ErOD8PplP08ePBYmFYgaYIWWGmY5mr1O+4Z9/wwbdcx34N4FuTpnvZskPd82zZyO0WPqXxNr3qEdgz
#KManqbfXTvW2Wk5BICwFV7i5+gLgjgH3vkLF8QoSgqpQtOPKKQszbQiyhbrQnAcHA8q2Ei6z6zkskNEST0jRb4PXZmUW2fXSa3KfQKiJTDcJ7ahsMxNa5kUu379tNpj3V6YUThJm8qe6F2tkHMBf558AxnxY7rEbGn6OacEWsdvGuAFIeZ74OabeZo5rFCw17abFuSVjZsnCIpvcYFm06dOy6J0afS585O9EhRhxxTQfIY9aensGemVesvxTZInhy3ol0gBribmTDBgqyaroTsZ7hrdc5lhbeS0yU8zabKlIf7CNLZuSNjq6gG05fTJrKzaPDVSWSLSzK20i7fp+NPhqH9U5
#ZUU/zzFhKq6nTNtrQ8PVWWX37D0lWGnnVtX3t31Y9f1lkn1sJ5Hu3v8GzdYgwrbIN6yRBpmvwqFnEHoN2VOk/s3/jWA8x6RpTV7wHXvEFQHE7szhpaksOcMJ24mfRbdsv57Hr2C7MDgTwZTkwGBPRsLvFTlpbuXXaEUtxfXSZZq9+YuCK4Vh9mQuLL/j85DdhwFnXXCTpixY2hQj6X2x3ZRiJGIA+9+Kr8yk6HgtL5pdZnpFD9Obowu9i1DGzv3cGVA8OafQyttzJx44Q46xyBfAIICVtI7u9ikFmzB2ydSCkw5vrw14zShDbmadgXBSqV40V/lUfR7onZpEoKAwsWXxSnHD
#1JjmhgrDz3WE0l0oYn0y9aQdGtpKqJoMQi0CbYPGDpTfW/NerHAQRNoDjb1i9S4QiP3A4h1rVroeJugNWcGTe8AqnHOB7C0IpfiWNNmMi1R8YaHZ0Rwnt4TyTFnHwshTZcE1zhJWf1Xgt5PzrGDyXDz8kH5FgSg5KSs/uAkVWbttiBKWt4cK1NUAA7EnhjqXP3dQMJiwr2IIak2kSabctjBcCXYZS0QM+yOrGN6Vcl54hWiZsQwWmbJKZiGrh3v1M9vbB9C+mE8B651cANWEkIF75Vc22TWWd2NO16PYZVbXgasppelo8g358q7HAMnsec+pzLTt2ZD/GPE6JEare3KeEDHw
#9Eb9Ir7NYXGy3b+qGLPaECzjBjN1XLspbw/HIT92GqZWhxRk1md07TG0zQAbA2zJuDbaz6bcl1Kuo745DW1O0dPDwsYiBHOCvSveWOlzTDVtwdHwhGGDzpBctKfIiZFzuzEP7+D2Frl7l7y4h8dFpJ0wsZxjsyzZw9tCoLbc2zCF6vttUmhNCsOnxUJquAL2dhqXYZwW5dclwN3FHk7XRCtMcRQKsEsc22DDME+vOMGr0pI6alo43WVNDS+SKamwQ0cV2CzX1Xld64BDXJvIEyWiSEfUT6DzaJKlNJ3lrMr4n2/CS4Bj1lnA+nCEwrtqSmlw5hSsqbC6shsKbgDMefFw58o4
#69X9R/gHTZPeX+LTj0KmA064F9BpAB4kUQ7fjqMMqJVxalkUr04r5bGoLZgKLuVkgJy0Ht+nEYHvk3ZoHI4hL5CnUvQO0F7XYB9hxV+mk+bZ5aZ6bHWIBotlmrHwTCumCkqXzdXXjoW3PCzQfenJTFhRnkFJ4HEZnWP1HW9xsFew2P/LFw6LeeAeP9o9xVEszvix8xzWocSOZ0o6fLJ+D0++Tgg/PhjKMKO3q1cOMCsdJa6apGcIewbJPY4jyVcr4NmirWxilYG4Btj7pgCqVrfVqWK+mDVB+g5Z6aIiK0sX5s6fbfHcG2J2+pgWBYW+mqFeyL/qrVb2Ccdi53XbPV1b0bmQ
#c9/oe+3nP4fZMvBsY7pKUmttl9lBZb+UY8mVBbvBd8yAwUc9GodZ2t0jyf3B2eVR/6w/HB73x/3fhoAXlhf9TeMIPy5UUn/ydUlYFDwhzIr8Pln/K3k9f5N/3ZD15jd+9ImXNOzWkmOYVE6+U+t/kzlkl1dnO4xX27S6y2aZ2FRDW6BE9hQy48vVeDuxtrlan9Gv4YKjkEacx3OsS+dq2roSkbfCpbKQ3GQrxxiuSOaIylu1CtBSUAXhouKaaxsdv/egKlXqlt2Fhs52z5MnlIxlxxC3NJhaW5/BLMfmMZMyG1prKD1CIwTH5uaTN6RM69sUZVkRlnKQ33ZvNHksZ9qCcxzk
#Z8COhWA1tYe4XSWXzdDWsZwvjtN28UiuHXWoLTymAGOVG5t1YnyEZKmD0XXE3NyuQOFYc+oRC/TA1IWrNMeWrDJoU1tp1SGONpVEqF1p2+v+w+QK73z+DTvbIj2crulmfa+d2RZH/Thdn5KJk7JG9A78yokThnpUvNtEbG78nWOviHMeVhIzEkeTO4Mmd5TKOwmGWToBBYo68zxf0oNXr26jfL66CSfp4tUVXs7BU3oFzs/r18fkBsKy/NUaenslO09uA7nF49WijWeS1WEVh3a9I9nqXJTawFQj9taRV49oBFplEgqlvLhV0zTKulVF1z6324BGWcoaOUWNiY9dnhpXdkxK
#0UTNeb4WjN6O2XUML652zppneCXj3T5bQ3DbZJ/r+FpbO/wN2qFo/pRSGUcRtiFglTS4Bd8K6X0ip9hAnT1Oe2jYtbr0dQsLV5sL8No6dZhSJNngwN8URzUdvsKeeDfCPhhVx+YLCZmvyqXhhE7w/+YKczOgXjJKMMcLNnjoUZ2WVd/morgVxTdXPnCPvWQsOy9LHzgv1azXgD0vf/LtHv/jIkembNtepAkxd27Eq1OU1CNLq5YvSpPRafGKMZ5Y82YbESfgQB/HrjF48d9+gYj6ciOR/tnu1UOeRPQ3vohI3fDa7iCV9vKhYtuqkvidx53/AlBLAwQUAAAACAAAAJxdO5su
#WPwGAABjGgAAKAAAAFNjcmlwdHMvR1VJL1Nob3ctUmVzdG9yZUJhY2t1cFdpbmRvdy5wczG9WW1PGzkQ/s6vsEKkJDp21ft0EjpObQO94zgIauDQCaHWbJzsll3v1vYSopb/fuO3zdreBGir5gOE3fF45pm3x+b33R0En3j639nkfHo8VX/JzzQtlxyJlKBbnNzVVcQIFyUjaJbhvFwgTGeoImxeskKLcZKTRJAZMoLxjtY8ubw4v7xYKz6fjmsQKCa3n0C+efyeLDIu2OoUr/7C92ScYroAZRlHfcFqgvBcEIaw1b6HcM5LtEwJRZlAc5zlIA3WoJISBL8KEGqUM6Mc3ZEV
#j9GxUHrnoIKgZSZSFF2lWBzP453dP3bmNU1EVlIFQfRe7/dWgXCV0Vm5RF+U4gozXAybPa6nKy5IEWsZbn7f9CdLCoYfoD6t81xJjzQyfX6XVRWZnRLO8YI4ItLWL43qK5YJEv1VcoEGk4rQjC4sDiY6JirxYKdZ1DcS4ECdC9B+7SJ/83q9wZYAHBicPFmlejYVmIlTQutQ7LFliTauMSTE9VDnVKSx0pA1y7M5Gka0FJ6eCILsPIntC/IZDcaYJiQfjJDrZBtJYwFKlCi4ertCNScMQGwvYUTUjHpwdrrJ6ySBWHbFU71fYiZD5793HN3s0Xu7vw5T4FrfZMKBh4pG2BFd
#I6rX+KpUBqYMMn1gt7N5ZtOOkc81fAXUZP2UtYDSbDqAlvVwbCElP7toXNZUKUihdlFe4pnMa9lK5vBgD92SBEM81BP5tlGMaAkPIDsZSkoqcEZNB9L1hAgVLCM8duExb9WushoyKm6M//FUvzuChSslEMDlLo8WAr3qQi2s6T+JiC4YpjzHqqlEJ2QVBLO1Pxg+QJHextv0HfRaLN6wBUevXYNG25Bu5XzvkmvQ5hkrVKs20bVhlQ20P7SwXGC2IGIU91wkzfpLsLaWKfAvziEXwNcQD90j+0XGwfIkJXwUQjYjEMJcrn/dlkRfETh8hJM00g2rQ71afy+3P8OFRFuG6ho8
#gky62d8/5mdQYBN2VFRiNex/iKXUCOKGBsNDMsdQHqMBekREzoEvyAgAfl37dAdSV9fRA0lqgW9zcmrsP9RODfyofYjPsUj3WlbvyX1PYFjsoeG4pPeEiYsy+pvLLY5pVQvjPUgdYoFlbhQVxIuj6JBUMLt+fTUKUX0coehTmVHU+0g/0l6IevFEhvqOXTnNK/DLBDE0xLTPoWr6ZvXb8sHt9Si6yAQ0geGLbFFroA9atWunore1ELB8MDkxgwCwTOQDs3QgwVMJYFrsoJG7ymYA6m+voL5V352c+H3MwdFUzqRqxpup7cgWt7YeRqWQhukOZps1BLOzljbUWNiW/O0jycv8
#p2aOdDUs3dsSllVi/1wWK4/HpqcC9MOe5kW9Udda5X8w9J7V8LRam0xh9gZPdIl2m+BM5ngzj5E88kc6MXVWdXmxAW5nRsh2FFKDnmeTrGJvYc+Daf3X+puE7Vm0ImqoXEgseFJWJOAVzYKpfO2ugLF9immNc53u7+SAP/CtuOwQkiapOI08sjCh+QooRqEWwNckLTlQf8kUJJevMOcQ5JLG6CIl63EGbZXDUQXhGngvhDKxFCITwFbme+oYA9MmuePqGAHjL8/onc8dbhsLZfc2c6bLSxXMDvrVLF0PG8n9/BTZpFaXdTjYrlIY7dMKJ2To2dhZsIbTqcghRduZx4H3Jbcy
#EClsLafbTuZkCermZ/qJTBiVXm/yXHIOHmSV/AS5BzPFLrCtskHOc3BLT97QK4LdXrhFl8eGsWnuoh+NvOLRZWxpZyNmV35FVykBqyzHkXO+VZ/68Ps4ikNa2teH3g4TnqMbTslWd0cOOlZLO7rZLmGsZNO6KDBwyAMU7u8zOGmBbXINRbk+ovcZK2kBxB2S+4ws/8lo2Kl19m6gCCa460xS2GxiK227R1vJs0LDATp+6gggpWswpQWLG6kfC0s4O56HEEx7AY3KG2LBKaOVCHu+bz5y7b82FOFP5huNt99EOF7UzL7HOqv4aUbRZeYPNmZcMwYpJw16mT0dLdLhZR13Rg4l
#e/SuQtzE3nKV0/NE3eNOcPLYetZw7qWszeFJwys6fbowh4ttPMyNyVafXNGf4JOXL9onkwJdQdp8M6YdT+RBuOWhbrvrdFSAfIiPHhI4x4K1cZsRdzxfk6etbl5S8lAp0nIk9xu0wmD7l53Gzi7ydH3dXHgZZe9aCwY3/pWm54ujvXNAPOtcYfZs3QO5it0O3X432pB6L7FiUhGmHj9jhNqAdWy7i6budRyQc+DtoEHe46t7e2GYOirnrX80oCXmlpfOYrcjhACbA2/HkcqN0C9wpHriDKWLT+UM6tnL4dKiYf7FsO9mcQ/pBW/0fwzkKMtoq6V9U516EQgL1XVN16kywy/N
#77jy94F++f2//vm48z9QSwMEFAAAAAgAAACcXXaJmFV5BgAAeRIAACMAAABTY3JpcHRzL0dVSS9TaG93LVNldHRpbmdzRGlhbG9nLnBzMa1YW2/bNhR+z68gGgOWsFjYXpNlaOKkhTe7MWK77RAEBS3RMRFa1Ejajhf4v+8ckpIoX5puWIA2lHjOd+4X5dfTEwI/yejPT3fDUW9kn/BnNJdrTcyckYXMqMDTghGaZ0TQ/GlJnxjRzBieP2mScSrkU3LioG5uR9373nDcu/tUofWZ0WSpmdIknUupAekAYkK6czgykEufGWGzGUsNkbnYEDozTJERXbGLCjQVUoN8suZmLpeG
#aLrCx4zrlKpME5ZxoxNyw3Uh6EaDKMKUkorwWUk7o1zoUvHh1f3V4HZ8e0/u1jlTlZwxOGHN80yuQWcKCq1z55kjDribjIeTceDKjTZskVxLKRjNE9IyagmIc5aDM9DejBSKzZhieQq2r+GA+rHsgrRmVOiSFsxlWYVaWp16l4FdTUckJ6e/ncyWeWq4zG08OyOv8I3Vl7xasIIquogehviLgZejAcSEGqk28eOD1/2LNV/7348t66DYsrcKaubkkvwued4Z4jkaFYIbd27pVPHCnA8ozx3zKIW4UwLXYK+JSbtUyl0nL3Qh2g4Zj4DclfmKKTOWnb5MqeB/s+wr3nTs/9FH
#ZjpAYgCNdPocLKDCybaade7p2muqGM0giy5JadbXhcB/9/b94/l5FygMi8rr3l0yMgp0qwhyto6sWrGDNGpDXknLxT8ALv01oOp5WSSoaIXRlzSLvC4x2VqcGc+pEBbLXSRdjHZU3nsJifU7yGnVGQru6zhxYyyoe6blUmEedXzOltp1oP70DSg0kBlzbrsqiknwMm7IGlO0yGWgu5AQBqikSn7yASR8gqyJ2gNsEnfuvu1xyrLuysVUIpMHrrnK0PdDypKdLo084FIMtZICD0B8LV96cOtDE3AmZUpcErR0rGiuBbWl0PmDbcie7Ctgagf8zvx2/fphJXn22LQqQeE6ucog
#osjlFJhJCGIKhdCaSYEZx3Pv7xX0GzoVrBT6wd7rOPa1aMVDCi/+k+FVRlZPFi9dCrOEnlJDfhRyioVk/ZF03X0vn0mAAz2DF6UJCQYsbuLm8ArD6vGBxPAVQ8ImHdoThKOiH7MXgzKSsZwUBTQei5iMllNtqy76+Yz8Aq75iexe/FJrsq3HATXg89d9eYEFAbkjK5O8JqkI3oo38js9tjtRtwGEmB/iDSMNcyiq1eiwv6p2OeHDeiIkZbbEaF0Tc8QEzEiW9VzOWLQLMgVNnr1aWzeVTsntCv0B0yITOIf1HBqwHWMFyzMchisqcC6FcwVf21EUTqjE933HZrsO5hYQPEYP
#LkKPhw2xtL5IETa4A4SgBIwHbQhJPqOCNVG1iIDwUuxx76CPm553Qo673VnWwQ2llvWDUfKtznfxC6IYpHwepN+BOq1090vBZSg2Z2+I3ccCAGvnDi7qh81owvsVenWqJW4Jw9XjtRKLNIEBpRs7uTSODYHNXMHIaU9y7HIEGriAaVcveO0DAE0jXcMNvJ7UwyHzfhCBp73AsV3HXLTrDTWVS5ERVHDKrCYs21PhlFzlBLYk7/SaF9bFVEICzJRc1B46g2WMQ5W7rbSATQfXVQl6cKgppjV01GYobP3061w9FpMDro9cnIJwx5U7dszA1bhJCitW8PD+lZSV6hL/ggQ67Si5
#3bHgQN4B0xuQ4vtofZehlqxJ0Nw/cFk+eO9r6/gkaHLZ1R9Hznc3kduSqh0fYU88xve3CgyHxWofg/nMNZ9yWJRxn2rbJ8Ga1F8UtPPOF6py7MPv6qJaFrCgMzLphW35nLSi1rfk9iVlhZ3rA8hGrJJ3Oy7aHVcLLCwYV+8jV3xnpN3nT3ODB1wN2831ZLo0Buw94MV3Nh1arwi4vbZk7+Jmz7Wy3mi5thicFOjgptxo70uyaHcz+oBfLmupnm8FsOcGtpiR2QgYLxLWCrMBO4aKL6jaOKXsZTsOlwEvDgb7t67g6XPUzB73jdTSMI2YOoMw7mTH/pgKh5JjawygZgRs9Qz+
#VRgq0RqNKdtKDWR9vK8W+vaQM+qeAymcSvgA3L3fl3ws/JUSVQ78X2F0xjZ9Xyu2DbexAyUOJekUasdBoHcXkfgI+5gbwa6p8swDCZ9TfTYzDvJGrvOonvs3ij4N4HMJP+COAdr+dW2a2uytDiV/c1+wwfafY7Zc/PlIVwmc5LdaLwT/KuD+GBA0Ur+rPEylFI9BNw6bR/W9+oOadKUQtNAsw0zbnmxP/gFQSwMEFAAAAAgAAACcXatXWP6uBgAA8BQAAB4AAABTY3JpcHRzL0dVSS9VaS1QcmVmZXJlbmNlcy5wczGtWG1T4zYQ/s6v0EBmkkxjT6f9cqVH5ygvba5AMiQZ
#pmVoR9hKouJIPklOjqP89+5KfpEdE+hLhgHbkXaf3X307Jr3B3sEPuHk16vReDKc2Dv8XDMaa6LpmsVkNiRmyVaMUBGThIpFRheMpIrNmWIiYjrcc1ZOzyYn18PxdDi6Kg3NNNPkODOSbJZMECHJmiY8zk07u1K1mSVcE7qmPKH3CQsrg0PfNaGKEc1SqqhhZK7kirDPqVQGjMfsPpHUkEiKOV9ksIJLUYIdH18fX55Nz67JmJplaX66rIVGPk5GV2TOAQE5ZXOaJUYTCKajI8VTczjj42rxOSxDY4WL0Ww6nk2rpE4etWGr8EQmCYscmJ+pXhobIHrOc3zRkgzIWoaZPvhh
#b54Ju5v8xExQA0CerC/Mxqp3q43iYnHXQUjkaDfkvt3Y8SM/Ih+eclBHpIsl7H5fQSsekWe7k89Jb8q0Cayz4IIbpmhib6z/fg4NP0Y9enfWr2PDkY3oRArDhGkxQoJruiHBmYhkDJGR2fT8HfmLwIY1U+Ycih981FLUTCMwZz50sQRckA89B35Auhd8sTR4cUrVQ7cPOGtZCIsE1Gw811wckBsO4KaZeuB6SRRbQHFoArQ0BmDqAQlW1ERLEktIq5CG0ChiqUH2kyEBPNwEw2n4Eu4y5wH7VGQ9gDOz9XXk3HR/v6XBl+Pgt7unbwbfPveC/Pbr4Dt88u65/1Wn22+UoFn+
#0Kt0w1FtX5WK6iqyMJ7IjYIKBjdUCazW/kwg0fH0KFCXxkE+JJ1e54/w7DNmBvIXXjKtwVl/PzfsfitmMiVqSPee9/bev6RjE0Cum5oBCKh3sLcFwTPu68LOE2rNYqLeIDAxnBQurB79S4HxZQBj3KEDpefbMd4zOFS9SwiCGqke+yAP1b5BtfafiIfdlStIzBVoG1iGTZM04YUigG881J1y/e1a8vjuNtfE4Sg8LXbeHR6eAEMMK5/0KrO5G9gDKk/VY45v3xoOzSrd39vWGD/GSjCm0soFPJi8KDt1Pw3pCc6Ukuo4r4KRaenwUkJJhrB5t7lTjwe5wp1LBWrfbtkdgTns
#SBI/vF3iW/OI6nbNVm8D55AUh2/XIbtmWiZ4zlDQaApVj2xMXU3YfI6tbg2cB30lKxmzQhdfnRrQmmbYKqE3WJ3GSQF12s0NA7ydQzOVG7f4hosYrwFCPlmAttrZA/2+0pV/lDJhVITkZslgs2oGQ/RSZklMMu3Fst2Pj9MUwSPKSwzWVUlvOEpir/UYuabiC3LelaBahd7NaaL9vuPalbfAqMz/PnZSUi3oITgXqo+v/6YCX0icBjEh5ZxWFub+EcS0JrC7Cmur4dcsypQVBrAQAeBMgQ7W+KTYJxh80FPpG/VbVLOhN1hQoRNbrQGBjCV4Uu9p9IA7zsQiwfbsxlDGYuho
#W0q91eIsXvjBqrfDtSykFbjIUjyDalNo9klwdfES8caTk0wbuRrd/wmptAMggYE19kONnCpZJx2RJYnDj8swuDmkoHUoLBtU60RYfNsvZ7dOy5DR99gzRGkwQbEKlb9fb8ltS0h5d4JZ8fzuYttQcMPhJeHLdufG3mvPpdOUIk27GOe46wbMpinlE00bqkyWlkYHhCJNMc3ANnirACXgprRblWgpeWRJCbqqFI8dU5oe30I2QaQdfmB4bHshKuwPQNeiJLMMwEpZzYK9K27wnABVQMnNY9XNs1JOLagW23UOVRV4y/tFVVXXm9s0Lp/ta8+2yWen71aJ9KfR8vq55g8fl24q
#OpdXuw1XYHxzAbLkFUSBYNWBqUaOV8Pw/IT+MXlTw50DdZeQ1o1tea7baacNzb7V1iHt+l2n5hfGUrcl94CJ4DCayo3AV2tgh1xo7K/6UUSwCCaG9haMmOpyCu/1RffYPhTOQG1aLmKUcNRY9IDnUkJtrM8KklvVEMNZCmMuC9CtbbLYWTK1xeR8BMjB53/vOu5vf4saLd27zoJCE3OC2nHBMXO7A1fWnbuwxHjbbQwT3TvrxtrzuYbjq9vcCDLIU5ebJkHmjybWjj9YSpi67ZTiMgrFLTCN8EGeHozv5bzmQEhuYzePRykTunxPthyzzGWeYGtof47I0RJOiXvPQqqtKAB0
#Ab6JRt562E8N8qYYMnMAjtZ5a4gYX5dAct91diH84BLMOm+Twsx/4dZQX7jeDrXX21SChKy5zHStr74mJmh/spSboEB46uIMsKyqKPL/wKheywTcr72mvAjUMbstvOZ/KnLuVXmvlPimBq7xnwmk4t9QSwMEFAAAAAgAAACcXcdD5VHcAAAAqAEAACEAAABTY3JpcHRzL0hlbHBlcnMvQWRkLVBhcmFtZXRlci5wczF1j8FqwzAMhu9+CkFySKDNA4xtMHYag7aQUxk9iERlZp4dLKU0jL57HTXLlsF0kJCs/9fn+8xAiqreb7a7+qXWboyntmUIEfquRSEGhBO6nsB6kHcC
#bMSeCDqM+ElCEZrgHKVh8JXJHs2x99qMPuvdvPWl/qqCYr6VzzabVFY/89vJB8gl9qTj0mjJRt9f12dQsMLfpEf4oAHQRcJ2ADpbFlZ1einWPgjk3ETbyZ0CcvUcvKD1/EpDsWQqywldsZaqRPJnezWRlyq5aCbH9K/H21J/GL+sDpPBxVwBUEsDBBQAAAAIAAAAnF1TJgEFfwcAAHoeAAApAAAAU2NyaXB0cy9IZWxwZXJzL0FwcGx5LVJlZ2lzdHJ5UmVnRmlsZS5wczHVWVlv2zgQfvevINwAktFYKdqiBZJ20VxtjW6Oxjl2NwgKWqJtbWRRS1JxtEX++w4PUZQsp0mT
#dlE/JJZIznyc+eYg/eZJB8EnGP65f3A4HAzVk/xs0/SKMMERRhlmnEQoYGSCaEYYFjFNUZwKCoP7eEbWPsVptHaKk5wgTgQaU4aOyCTmghWfSBEMiVCDQefJb51xnoZKgNHQh5kHpdRjqiZKeeirwgLK8cy3sM4P5TMRhPl7OI2woKzoXdjhFStJvep11L+VKylUIkVv0TmgitPJRTU1OC2HndnHRXbbbDmsZ1uLwE4PsZi2LzKDGs8TZGWgKWEExRzNp1gQsAf6QJRJ3scJsct56YNYIMwDI+QjuX6+Bn9eIyxlgK9S2APX5t/98GX3j8PN/Z0vw7/W5NPeye/HA3hYRThh
#BEcFikhIIxAKftSA1/S/8wutgc9jEU6RXxmkZ5wiP97OGWWR57xR5shTHk9SkApmyIEjL54v2G4HC1xfpBTIFVuxMLQg7GJ9/ZgOpAS/+R5stFUIwn2rrreKnvVqQhkROUvRu6/IOL5iwQZSBAN9e3HIKKdjEZzF6YvnQclay0JQpva5oV1mxaAbq6z65n2+k0levXyoSV69/H9N8vnuJhkqSjVt8mhItPgKyrJ4lQZuByij6IfB273OIEs9HORWnGJW/DCYWrwDcARUOr+4nxVf/zB4e3ki4iVGBJTv/DacvVagERljkNZAKqaMzlH3JOV5llGIqAhpSguZor0qAXqQpyEx
#I5xlSQHaUb0myszrLVQEr9sActO56VR10CT8slq+p8zu5rtqoGVXKVRiWHWGVVq/WNmGKiDIYLwXcw7znRkjShPle7kD6TfBclIrqIAIys1bNMySuEKvyl8/k39rytWaeIz8fkqFWeyWkhbzM7McSWnrdXFdY0QNhVEqNEzXkEfmbX8aX+nKr9UGH+G5gcdIuCsiKRG87DsCex60QwoqDLhQvTpWno+qLsGsH6p3FlLpvfX1Ad/Pk+SAnU1jQYYZDonvCOi5cE2knR8Ot3Mu6Oxg9DcJxQVE3pG1TrnNDTSsoUhBCYRjbY7lacNShhKPpbrajQUg0dS1r1yqEQmiSVkXR6kj
#0HO0oprBOlUAkoSTtrVyf4srV3UA9FxUj7ztS2VzkP1mWT++QxKIeA7MJCY3yWYvQqMCmnA9qDOjk40YnSGcyjepS2BQVu/EB+kVvSQ2dhxpD8tEVVpevfMSMMggHVM32yjXK2L0yT92RtAg4v2afLUiinmW4OLUWdgegruzTBR+pUEGH/L8HV1MIPpvDKVcFFXROWMQwf1TwkYUJkFWwSOoIdB2j2URhJohPSTdotLKwqEB5IOljNe9BdROedGsdHkq/f0gGznWDhxiOMaA8Bhj2L0bYLAxnCQ11a6g7QQM4ZcL3GLYoGJ5cvyFeKhLx/mw4ILMAvB1LqaUxf+SaDMMCee7
#1yHJJBbgV0rmvkMHRQOgQ6hSWC1glzGj27vF23AW32QTWae/ddbuVwZuHKEXfFe6xC/FB4YE5aMadZ6lgodwY2lKVGElLyjmmKWyGRNwhoZHa7cqFc4xR/wyzjLIg1GujI2VN2CyDANFPl7PijpqSyZaq2gv7pA0JtGZUfyTSGkj1nJoD6DgSb03u7zLPYSaae2z/LLjwJ3ihEF9qYwHrySGh/rA4bYZTv7wfqnUXfq5O5Qckt8qann1nXqIlqncOMJbnrlv4SL0vE0v35bnHwXnPdHckrd/er52Dz3y6sySvIyKe3NdrYr5YgV628pty/5yoSY7xNu3VtqJXhXAMhs2TjTN
#o2H91LUY4qjf6JbXW3fTNz39umnx24AbG9r7wNom6neCdi+NE7ZTO1NitxhUjXGvsUB+jsiMXjnNgJp8zAjsafcaXnEwgum2rUR78HN67hZ1NV2tNxpusmpgu0u/3FpRUd9UOgup9crMJtJb1bb78vt03vlapH7fYa5H/GVBpM/FnhuU7ZchrTV+M8uSWBZ4YI25/7aquTndVMV+DAoCTdTg4OT48ORYSzGN2BalCcFpoM9yaD6FVksKdiSGdJZJT64C6DDJI5k/z6ClGIw3EIVzF5vHUCh0s3vrAaq6t38PIM3mH3yX05rWsNONbNM8FZA1njUynmwA3/ntvyv0WSUYuVp0
#A7YiqMDJgSvJkRsojU5XwEMWZ2Jd7UmOpgLHKZfH6a42ZLd2baGL1kfKBeqe6wkXyuvFomLr53CK0wkx/m9QC/UhRZIJA1hgjQTakO0CV32sObRX11mmeI5hEa5nNslbZ6e1Br/WZLcEZntA0lrmbrV5S2CGWKbcu5wmVu2sIQlzsGxhv1STmj9NLNDn6dPahHv0wEv22mwb0MqXwL4L3P7VTQkVpZo86E8Eeob68kDcQn51MGssabnXO7JJA1LACIeXKJ7JBAcpIE8iJAuhuuGFc3fhZoiFZIZGJMQ5ZAWZSlrw2LU+wJjLn/pGCQ0vzb1Nywmku2CAlk1KEyzGkW3+btmd
#TnARgko+bcOr3/RLSG7GlTsoj1ALdgiavalJky1XZjr6bjr/AVBLAwQUAAAACAAAAJxdy1nNHXUBAAACBAAALAAAAFNjcmlwdHMvSGVscGVycy9Db25maXJtLVVuc2FmZUFwcFJlbW92YWwucHMx1VJNT8JAEL33V0ygSSGx/AI1EQ+GGMBYDDGGw6ZMYeN2tu5OBWL47263HyknD8aDc2ln5723b157PQzA1SR5XSyfklniu6ruNWXS5BYM5vpTKNAZiKJQMhUsNVngvWA3/CilQRAEeGQjwIoM+QQHYUjSbhIMb4OspLSitJLxC1Wou6J4bqS//K2FMCKHUefgzbJxGm+b
#TZigwpRx6zj2qgOEywOhgRsIqVTKH48D/xhC8i4LEEq1TixIgkQqJIZcb9HDZAajsD4cNyaqMsilIQjZlDXu3KrOZWq01RlDwtqt3Yj3xHpGIU41sZAuq0FHnKwlbfXBev6gf2to0JaK3TrJXh/iOVordjjVR2jfYfSAHK+MIKv8R4D4EU8QNbn6NNELN4RoDPFKsvqJ6TEVeFoyu2H0inahI4hnadWt6y1dXwde5x50zv3mjfuY0NOj/mr9UDOhLHaT82W+TTiwQpNLEuoXAbcSf5Fxq/0/Y774vc/BN1BLAwQUAAAACAAAAJxdect+ljoBAACYAgAAJQAAAFNjcmlwdHMv
#SGVscGVycy9HZW5lcmF0ZS1BcHBzTGlzdC5wczF9UtFKw0AQfM9XLG0hCZh8gFixgi2FagsRQUqRM9mYk+Qu3G3sg+bfvTvTNFrqviQ3uzOzc8nV2ANTcfL8sN4ky8SdbN02vMw0UIHwwUqeMcIMWF2XPGXEpYgUVtJ0oOSaIFeycrOzutZQM8UqJFSxN7728kaklgELFKiMTmSHVpb26ex4DkEkJEEw0aniNV1urIDejuzgaAcRExmc63ENW02Ki7ddGHaKthRSowTcBKGDWs89JibCvcwQpmcEY5IruUdlaI6g95zSwqzWEYcWfoY5a0ryB9jB5CfgFJZVLRW5yHNzSXNe
#Yu98uAcLbhgVv0S6/Xutvtn2b539P+5nMibmM1LgX/ghfMFcqjuWFtH69R1TIwaTl/hR8SoIB1ZOuP8RZkeHBVL0NMAdfLr0MNGJzJ9ordd631BLAwQUAAAACAAAAJxdnLS1zHIBAAAhBQAANAAAAFNjcmlwdHMvSGVscGVycy9HZXQtRnJpZW5kbHlSZWdpc3RyeUJhY2t1cFRhcmdldC5wczG9VE1Lw0AQvedXLLSQREhBwUtRsVYrRWhL0yIiPWzbSVy62Y2zG0uR/neTTVob0ZZGcS5L5uO9mTdDLmoWSa3hP/X6A7/rm6/M2lK8AWpFKEEImdK48qZ0tkhioimGoAmb
#g9AsYICECS3TxEQBegEyEHO+IpxOgTes2pUVJGKmmRTkHrTXKeLDAvXGgI5yzHfDH1OkkbNt5bnFuVz2Es4dd/LFexfFeuVrZCIsBZVxTeo5rvG7lnlYQJxNuNnsqgy3j48vTIMf0xk4RY3rFt1khqATzPsfIRWKUzOP9wArYg9BaYmQl43FQsilsE3p+pOyQCUevBL7FgKacD1O9RqgDBgHuxrbN0B7idsJYrq1LL8i4y7CXqp0PVmSqsizLf+RhLMFlCZqnpS46tk59mgE5JIURQ0/meard07P3G3m4ZPYQJWO4pfC7cxVGSnraW4TryMxorqFoSLXO90e0O5o0c7/WbM/
#EOtIlQrgzX9jbX0AUEsDBBQAAAAIAAAAnF2OoC43xQAAAFYBAAAuAAAAU2NyaXB0cy9IZWxwZXJzL0dldC1GcmllbmRseVRhcmdldFVzZXJOYW1lLnBzMU2PwQrCMAyG732KMD3oQZ9ABREULypODx7jlrlB7UqaKiJ7d22nbP8tyfcnf2YDBV9N08tuf0i3aayCjiSejQMEJszxqglychlXVqraQF2AlASZZyYjgNZOmO71AzUI8o1kqgYLVXiTRXxDMllzRSbXr1Ocnx3xDu8E73hy2LpgHtEOWde8tPbYrlYRdc9KshJGP8v4tyEoWWodXC6B9zd3+AAS1Bp822w6ctUm
#D3Qf7j/l46zz5FSg19KjA/GP/icb1agPUEsDBBQAAAAIAAAAnF3PXCRK4wEAAAcEAAArAAAAU2NyaXB0cy9IZWxwZXJzL0dldC1SZWJvb3RGZWF0dXJlTGFiZWxzLnBzMX2S0WvbMBDG3/1XHNRgB2qz59CNlZYMs5GEeCOU0gfFPsfaZMmR5ELo8r/vLMvbnLTVky103/fd3e/mKgA6af6wXK3zLHd/GzRKPKMBWyOwthVHUBo6WSoQbIcCKvpFVtRQqKYVaLGEomZyj6Dx0HHN5R4Yfe+Usmlw9SmoOllYriR8QZts3P0Cme00fusFDbw4Y15BHJpC89bO10yzxqR3SlrG
#pfmKxzja1sxmVTSbwQupU7mEkyukQC5PHPISuIRR5G7M591MSjpm5u3OLcdHj6TylG5cK2iGuJBIhNDqDnvzglJx2aG37084jOaja/G7ZtII5lpOyBL6XMmCoyjfzuZsIclxGFU03keTsImkMI/G9kN+ms8zs+yEWOltzS3mLSswHpK4IflQQ8pTcAqCm9cWPlm6okZLrFBrLBONjXpmAkpuWsGOfv8taiiYZULtez6uYa9V1/Zb59YAhfjFiIXs3lwu/94r37btZtC+IMB1OE5pS6poxypfYiAhAt9/QuR0ktaGB/gw4cX5hGOHa80bpo9ZaWh1/zCirrIJSW+YnOPUt+gl
#b53EoOTnP0X1r8fn+LU4vyFX2iar3U8CApIfkh8IvnOzS9IGWQ9btNAcZSmOS9Zg9B9clM6D1WPxB1BLAwQUAAAACAAAAJxdGEpDuZcGAAA9FwAAKQAAAFNjcmlwdHMvSGVscGVycy9HZXQtUmVnRmlsZU9wZXJhdGlvbnMucHMxxVjpU9tGFP/uv2JHeEZSsTyQdtKWhCMHSdMmQDGB6dgOWctrrCCvlNUK4yb+3/v2kLQ6TEzStP4A0u7bd/3epd1AxzFhmAcRRXwRE+RHNOGY8qSD0oSMEY9QQMeBjzlBfEoUUTRBUX5sEjFEsD9FjFwFCWcLRCj8bbUTnwUx3zmOz+DM
#5SmZRTfkD7JAu8h+TkLCxYvdTHaOw5QUhPK1RtrjEZNEPcI1RWuSUl9q9ZJw75RcvQhCkluYoE8tBL8YMzxz5KP49U/EO4hhzhtMxxjYLtxhsQ02BfRq2GaK3QnmU7nptuS/NriMg8mgiRD6TL95gg6Zh5B3iufIO2QsYk+UlmBCrJgwPH8dUJIAl5yhl8RhwJH1nu2/p5akk3820O9RQAVUPKCpQiGUhx31jwBi9ArNAxA6cJWAUHM/cPRCAC9b8nE+BQ2RAyteyAtVus+ilHJXOy1nIjTMSPrtoHBU/qD1UxL5FHOhkNJmhP3rJMTJVASWiCdKbrmkdBI3Z5ApJNa7h3Sc
#XMBZxxpYLvIAIaH7Jtr+krYljSWrXjpSYDpbHb30mtArAQ3adoGnaZgQMSwzCzY384Vl3W7t400trlU7tywwbEdFVBqg+CljAD1khowY4ETTMNSAJSobxiqJ2hMcJiRjdkomYm1FzqlIhUyViepkZkJqa6XvQrl7xoKZU6ATTJCTJcXOzqvkCDQ8ZhfTgJNejH2icAOooDBov3PMuALRfmS7VZB0IBPDtyVhSiFvhjkob7+7gIIUzRN0mtWbw3EAOYvOCUvAn/Y3sh/0nf3HY+XpPc/dh7drBcde/91gONx0B8N2TUgDcpIhBKY+XXVjI6bZGS0feeQjsj27VTollTZPVpWp
#BhhEZP+k9yxNeDQ7Hn0gPh8e1E+IX14rRfwIhWRkNZIalpZtr1EvW+W3e6Hj0YjXvCtD6y4PrIk58M5gB5hvRBM5glawd/DZ6r+zhpuWu5utP8cc73V/cOvQ3yWrnfM8i64JNSHOdxqIgU5qWTkto+GgpoBtN1QlAsWhGqNldiogbct2GzWHLgkDQNaJoa3dECZ76nnmDuTlnqmYJZaayoYC0+BcNeWCQRXxLjCjooFZvesgjsVTSpM0jiMmcgKwn+EQitkMXvKhQ8pFdmGjLaqbXYkcu2utj929MqiWOYaV3dJm6dh6WXRuBEa7Hjg5SZPsfKNOLpFrIhcblZjSjmGEp4ya
#vmnBzuMNudnt/XV0fNJ71cvP6rBJEEZdgEqjBFMNnA4BIJgCMDWGSTFedqqgqkXR+Mcirlobe8Wc1xiX3zTm3ZQc4GYNNps2m4bQogmLfruqD0v9lBeL5FZ5pKq8mQzaz/cNukyH1aGRzxONkVDaLQFfVTmrm+N5xMY7WZXc6295v2Jv8sR7Mfy03fllWamXX21W4ecmq+znF6CFvdKufgqh9uMDGFdORKg75WrVQf3eIuFk1n0ZRiMcBn9L4d2jdDYirMcXIUng6G/kVq249/PQx7s8tP3wv3LRn2u46OFP/4+LpuTW2d8ZOGLWgunO9BGMW667L9w3WnCSGFudQQK7Zefp
#UvZUkBpdC/TqyfQ+i8TWE8bwAnkgVbW33FYpojwoiIyQCWqyrratrCo2pI/UaqT16YuH/nB44JS4VSYAjZgUnw+R4BaQiiwwpV1ZttBSt3tkPw0oZgu7PoMAwwQ+weT4X2FaHiYe2MDHKKuyEudeO4uUI5EnTFGtX1lXnvLsn7/A5k0a8mA9XmMywUAN/GrbhpnfKW8KSFZXTUlyv4i38noAM6VVCWLVirLRq5yJxlf2W/hw8zFomfdLdRDp5YR8TAn1jYiucjZfPUbiED7fkD0YWHYHwWBYWhsMxOLA/u6FSgXF6kplan33kCLTcc3xxI9mM+wlREwNYsqE4oDHxA9g1EQi
#6jLfqplFLWERys3zSGPF+aa5JKtWeixRM0csPqzlBUK+3+2JWyPH7kBMfUYvInYI3/yeAkek0KUezNHSLSJU8fmMLqaEkYL47s/8S8Gj3rmKKqjhyMvfEZlnvFUh1Aaou5vsjkLeRO2irUcou5EyiB7J2xRTaqG/uI0qfdOVW+2DZf3bba3CLfnu5h1QQwxOUdga0jto+6FrXPVo9h3FR4Ri0+C6osJ+VbToBtPOKqoZLVobJzPkjNzy7iH1o7HC+C0N4Jl0XxKuVHByNq4ro+aQjp2+P8VsuOWua41Z6L+XSQfOv2RUcee6ZdXToX0J4QXF0Ba5s2z9A1BLAwQUAAAACAAA
#AJxduowTHy0BAAAUAgAAKQAAAFNjcmlwdHMvSGVscGVycy9HZXQtVGFyZ2V0UHJvZmlsZU5hbWUucHMxjZDPagIxEMbv+xQDCqtQ9wFK6UVLkYIurj2U0kO6O3ED2ZmQPxYR371JtKXipXOaDN/8vsz3MCogVtW8rdZ1s2zyK9UGfbDkwPcIJAYElrk3lqXSGHvhoe0F7dCB6znoDj4RhDFaYQeeq+JMXjw1882y3i7Xqxt4uUApgvYlKILm4IxFAwN3kUNdtpu9OrSwFzogSLZxznFsIcRxdcMbU9A669KuDUSKdll7B189u/h94XsHLceDpOUh65D2yjINSP6XmPyH4DxE
#P+jQYHwzgUXHep+gaVG0LQfyOZ+qGD0WMlDrVdQ9o59thd2hr895rVKEx4xXEiZj11pl/H0trBhcNWfyQpF7wcOkvORQTqdwjIbpsj9Bnf7FSKldAa7F72fBx4X2o0npFafiG1BLAwQUAAAACAAAAJxdmb6s3QsBAAAGAgAALwAAAFNjcmlwdHMvSGVscGVycy9HZXQtVGFyZ2V0VXNlckZvckFwcFJlbW92YWwucHMxjZHPSsQwEMbvfYohu9AWWx9gwcOyoAdBVPQkHkI72Q3kT5lMBJF9d5O2WytenFPIzO/78k028CLpiAw6QI+MZLXDHhR5C9vQkR549yhJ2vAm9sPw
#jNZ/SDMx4h08JUrJaDgAexB7Y14DUhDF5iKcxiOG3aoHFWUZDKASL42BmO/harLVVh6xbkAcIhE6zpBoshWfEFRM805aBK9AQhiw00p3o0ShoutYewd3yO3kn+lbTz9vh68CUmkF1e+A1wfvWGoX7vGz+hu2rmcy15ancDf/WNICjZYz2GoH5WUjZQPlKmyZnICQI7nF6LyozI0qR3yK0qT02GfsIS+lXU4zWY/ghBcrfvVV5+IbUEsDBBQAAAAIAAAAnF3PqKo3HgMAAIsHAAAuAAAAU2NyaXB0cy9IZWxwZXJzL0dldC1Ud2Vha0FwcFJlbW92YWxTdW1tYXJ5LnBzMc1V
#XW/aMBR9z6+4UpEAiUSd9ja101A/JrQOEKGqpopVbnIhbo0d2WZd1vLfd+2Y8FH2vryQj+tzjs8915ydREBXkv4YjsbpIPVP7rpB9gsNqJUFWyCwsoTBpaF7ZoGBQYGZxRzmyOxK03ehkeUVaFwqt26uNL0TsDKoTRLVJOP+pP/9ano1gX5ZDnLTkE3fMRDkloOwPC4T75GuawGHaEFXgHvhJOXRcwiOeQIj2pOGkmm2REt3kn6NZ+ULqTSVBKLR7XR8O93aklbG4jJJreZycT9LjksXOLc9cBZIwGVpK3qrWZVEJ5+j+UpmlisJX9HGt2RPmqkS89oRePVMXlinIb03gW7W
#qst6xz4dONGtd3ACd9wWEN+RtsG8B9dKX7GsiEePT+Qu+UprpAGpbEE4dd+g1CRJk2znSw+Mcn10bc80Ly08CpU9e/RWwWQuMHfSz+FLZ0cEvB1yvUKrBvgUqsx962EGa6q8o3bgpm7iM0Q7NQTQF8KZdBzuIdnWwrrrJdU7clqCpQfobhnEJHtPfEwGZEpaxskMKiCwdRSd/Ws6JsE2JRGsZtII5pIquHt2KRDcWLOZnJAM93Q4OCZMzPGBubxKLyaD8XQwGjbUQx9VJCN87pTMXIfQRcbhMkMQKyY8oGMUTC5WbIH/1+gkMAyJeylQUvzIODX3gg+d8QYe2HM4R9MXZM/U
#70l9TKSr5ZLpam+ajk5KGJJWvYlzR+Od7bR4DlzCbmlA8/WbY+/8SKR5PmsK+Rw6LlrNiuRouAkbXPq4XCGso2b5Vg5zWfaK3gPtKmt2Q9K8MSGczqg4xdoxPy7xN6wg4MbXHEUO15ojTUTlIraHeAJ9Qb2WlDByM3umOPkDb5Mx4whdGgv606BmQsYsE2oBKK2mY28Xy1lSK4yp57UAt//63bqpre+CGc2i/TaE2JOK87okNOOGMp/chOBfqJy4lsySke2fnSf29qfoxm3HGTIxu88Kpmenvz+enn6g8wgFnXav0O5Be0fQOzudge1LLIWqNvkzm462yVOlibSvF4YOo6Ae
#4iflmtgI73bDNtfRX1BLAwQUAAAACAAAAJxdU+WKG8sCAAD8BwAAJQAAAFNjcmlwdHMvSGVscGVycy9HZXQtVXNlckRpcmVjdG9yeS5wczGtVdtu2zAMffdXEJ6BxEWdDyhQYMDaDhl6W9IgD8MwqDZda3AkV5KbFl3+fZR8T52uD9NDYlDkIXl40SdYoCmV0GAyhIQrjI1UL1Awk4FMnVQXGPOUYwKlRnVMMiW3Gnh1a2WVeszExMA9QipLkXhpKWLDpYCvaKIVaZ216K8e0CmYYhuYum97Agt1zTZ43IlSnqMVwSn4fk/uYpint+T3WpoL65BUAqNKdEqh5/5M68weinja
#OoEIH8E/8sOegoNWUhqLqwnw83RwZ8/0m+QisgoQoHg6Wb5og5szxZ8QJjZNPQnfGi2LnJvKqme7Wp4vbhc3F/PLcytWKMzQNoQ/sM5QYXRz/5vIg1eIhDTwQxvFxcPPk5O5vi7z/EatM25wWbAYp8GvEHZkuMScTBrLaCX4I7EzwE+lQhZnREuTNXDRo2CfnIZFF8T0DnWT0yV5VyyvUmux3OXdS4HwRQrDuEAVjkHaE5MGF3X5+mfnvREFW54nMVOJ83LqQnqfkqaPDrrvVbUNf3I0GYlmX4K5xn+CTg/gh12LfyRx5YZ1mL83tBmxdj1vK4DPhthaoJb5E7qZvFXS+m8u
#ncxNRzsnHYqq7JLhLJ92Y1WjEMUDl7Paict5V/MFgaAi9eJ1KKMu3kyoxf4/lR93eIDRd4rdr+4oS+NV3quwTebgUDVJhxBJ9Y7euP+xSYSI0dasZnlsoYajlDUt2MRzsP2635gZ2jEdlPMF/lJu0GRUOdjS4oOtkvYzQ2HXthUbCSmnENtnZu99ou1VydtmnUFA6292/hxjYd+e2RVqzR4w9L0e3wE5NXXzVDw2bT/X30uWV4/dyCw0lDmbK1qcxONcn8kNEWpbABNLGfgzWHOTydIAs3tNYPUQUj7ulXX6x11am1IbyBg9IJo/EIjdwZqLGJ1KzuiWqmqYMn7NaM3gSrD7
#HFuePsaRy973dt5fUEsDBBQAAAAIAAAAnF2b024vqwAAAPsAAAAgAAAAU2NyaXB0cy9IZWxwZXJzL0dldC1Vc2VyTmFtZS5wczFdzsEKgkAQBuD7PsWgHfSQDyARRERIZKJ46LhsYy3oKrNjJOG7p0tR9N+G+X5mVr6AKVFxTk9ZkRRumpMj92Qs8A0BH12tleZ6AJZ0RcYL9BYJjGwQWnJI9URoGDpqFVr7BZHw16LqjWLdGtgjL8tplc7VpzunKwgWVpHuOM4kycZG29aw1MYecAi8mXth+NZzyD0Hf6WEsfloR0chfjWae1wWuzzdHHdiFC9QSwMEFAAAAAgAAACcXSQi
#8uvtCQAArSEAACkAAABTY3JpcHRzL0hlbHBlcnMvSW1wb3J0LUNvbmZpZ1RvUGFyYW1zLnBzMa1ZbW/bOBL+nl9BJAZkoZbR3Mdgc7g0Tfa8102CON3gEAQLxqJjtTKpE6mkRjf/fWeGeiElOnGL84c2lsjhMzPPvHD8y8Eeg890/t+Ly6v5bE7f8HMteKoZZw9K5YJLlooiV5u1kIY98bwSbFmqNbxfKLnMHquSm0xJtsxyMd2zIj+ezU+vZ1c3s8sLR6qpSqnZyJQgQpVstOS5BmHwJ2e/zS8vmgMn9MysBDPim2HNert8zOWGLbgWMeMybVfKav0gSs0O6en79tRMMtxA
#4qUyFur4cMIOp+9p6aGA/0vBSlCacc3SbLkUJepqRTKzKYRmDxt2quSTKM05KJ/8ppWMp0PdZJXnViO5MatMPjIBoKfshBU5Byx3qOI94jfwjwRE7EGwSosU/l9w+INloDEJQ9xSyUSsC7Nh2pQgbtIeqavFCvHuk1n2J6CpUda4072Df+4tK7kgZWvYNyo5JX99qL36nUQVvOTr8egP9GtsvZctWf2AJZmuIcfsO5gIgbH63UtwsYWJy1ukI/Licb1velNm63HcOQgF0IokE/9jESoQuaeR+1+2rif1vQ2WJ92O5jn6hh6GkYP97lmCvHQe5gqUGTxNxSJb8zzwQlUPufC0
#d48BvIdvqdYtfb9NKfuvp9bL3t4vr4ezkiIU0FoYgzSlkMZA6gc77Fz+fKxTPDyvhCTZzWFgqnWmNfyJkdE8NStu8FVRCo3HP1T0FWOky0VjLcQ2SnekAmMp9pg9iRrChPGlEZhnnnkp28MkX8MKFxlmBPxOqk8YSMksCAEHMg1qS5NvWFqqohCpH2i/ClPj+dja8Dznj16ktRDvVlyvDEe6jD4p9bUquthuomh0AQDpqROaCRqk3jKF8wzkFf0fsRnT6tglDVn/xW4dLQGKJdfx1pxQi70jUfddmJAg5GQnxeX4bZkZkdzWpt2fPUqF+EM8i0h0hHkZ7WxpRXw6YuJbIRYG
#UqGX8bEaVOCWaDT24cXRdD8QDy3CV4Niti5UaTQ6OoO8XxR5tiBuT5h5FvzrhKjgKZAL8rMOlz+qMKiHTcQc1j4J63QB1NOvhQtaDvL9gwLG0+na8hMqiGZXpyxVwsaBrgqEPWU3q1I96y6y6GC/oEzQgrQAKLyoedJFSFHgdtyG+5MT/N6iRcrzHEviptYEjxSNVslnLcoJS+YbDcFakKlQwrVYKzDoDS8fhXF0b081/KvA+F6IVMgF+BijqsE/Yc+ZWTkx2mi3Ad9C+YT1HPRbwZbFSmWLXp2zHq0JfaOu8HTtxh5zgu+qwTb+HcBzo8oNVigkXnw/jEMr9IqblROkWDBG
#p1WJzcKHKsvTQACf1ZT+A6yAII9ZBI1H5Mb0CNKdyp9E2h2CUNpqZQCaU0yDq8fX9mlC35NPEI4lz+mLg50lZ2WpyhNrr7lRRTzF504QQQxAW9EdZ5BnbP+zxETFgNfLDHztRC3j6GizOnIPasLSz1njG6FNCGFAJVp2A50X+yT4Mo6HkK5K9ZSlogWDILpyYRNKQPIA2h2Q2Ij1dHZJtrg/OoI8fvbNCIkOGwdExCyBWhpNv0APGO2AjMy0rjRFJme0b0eAIysCu03wcs1w/HaOMhMUst2Eose9PhlD6b07L6DYOYfzUmQBNcte7t5FE52BpeViQywEfYgPdv1p95bVj1ww
#HdS+mADMmbRJ3TV/FMAXHQ1R+ZgzMrhIZ0AQDYDf73lAanBTzJ1ewwvJdZbihn91KafnTtrE/mLe+1vIbSK5fPgCboIyPvrT66nZS3/9uSrP+GLl7qjba1z7mmgKyEbw0dFMXwAFLsvbFcTlvIBUOx79GTutadda+d2q1RTakApKZPJoqGn1DqZlelFmhTmyOdlrWiK0QxT3dznuvPHbhLYuNSWNShm1araIQRVkXhmUCuoFl49QQ5/BCGzNUyhnVKuCxY8KZ9m9plLZ9se7sb751ExqPidpmrSlh0UWA1ngtWW0oDU2S74o6J6iSRT75PLY+u5d+/Kln/JcGt5Qu+Gxt5J1
#myFS+5aI3B0G11sBrEO3Nv28hAUBqSEu2Pa12YkXKO/JFFs7e69qntQ3Isi5tj4HqIJcyGQlXrP9ge1gioLlEPFYKpTMNzaVkXdPiEccJx/UhGHf9KyqPG3bD/Q/bfYJkoolr3JDRAlw31MMPUf+nHjux669UaIPfLQUHFpb7NubQDq3T/SdJ/1+i7Hr/T9ruF4Br8+eNxy5lNT8sOZFhzexL7weKSbfjps103rTLKX6E33MNHYav6tUlHJuoDd72FwI86zKr6BlxBJsNRsOWVt4a1tUcTClBLj97tjn3k+ZyA9Y3+VE2l0j1c+uA7SvJdreJWz+NSsKuulaPUMJzN4ycPrl
#XC6gwitprx5PdeegluwW+j68cdC4DV6l4gk6cMiAAZRthmJRvL9bGupuzF4q6u5f9uaHmej7y49kIkdwuDI1iQiJ5TkuyJ8+oF4AsuNe2uqRJuBoRyQOC/RWFfFeS4RC057CUyOg64ebi7gCaxu0Nvr8WjxChio3H/gC8Nk0ow0voaeFc0pRRn3FvMnA1iFGUntg6JPE0rzBN7SxbS+l8KcHA83vWhFkxw5V0G4kuS8hZJd729mGSkevzgY2/1zcDmAFHLM7rMDm/xOsPjNqTDR22QFUs68W8+OobEleqPUaoy/PJNbSBdydcDShbLaqOzdMUhALk27a0RRwGp4vadbB24Fh
#wTU87oKMxgY4tSCuHrP90XgYy9FlswoHg9F9vN8fVo+s3HrAcfxmc1sPSKi/ZVEzL4mgO8efBd7ajUjs1n2auECyRdzejju7qsMa7zvxUmfCFq9+zvB+P7azi6EBUNa8GXTNZCq+Rfd9Ihw6eDyzugfj5x89nXuVoKWli3GQm7axqN3teiSUsgeLbCbqHdqvnp9xON1zt1NBHcKCswy2kFAjfWuHCu60byP/W0sKTxA1Rq0dEWw/FocmbqQNFxNd+gERzLAH7BLjCxZq0bS79i5U/+aGvXRpR37MENYpqzuA5tepup+7zVJ4izPFZ77RTu+clZ1IDlUCghlHpa37eTtUbFpe
#HKE5jXPbRv/K1+Ay/9m/r/y7VS8LBmboUTfFnC9UIWwMxHXfGYLz1+DWvj2i6U496ENe5XhNBQKzQwAH4Q9CGD/vMTpP8hw5oPvUwQ/GeVS37pY0wzUY4lup1KNT64DXhwHeDDk8GKjDsrFJICcO5ARyuYfJlejkB3qwNT0MR96enF3zxWD1j6SLgHkO8Dc1ktn8opZn68zYyR39qm7BYqwhjLaiYshgjCqcveMonrJ82GAudBqHdlSqW+ld6lqP3W9XtwAHh8MS3/XeIVv7cYespJ8/+mt+ju2PGvuzqXYmJRWzEmhunnLD3x6RNj9gDZftvez9DVBLAwQUAAAACAAAAJxd
#XfE+iGoIAACCGQAAKAAAAFNjcmlwdHMvSGVscGVycy9SZWdpc3RyeS1QYXRoSGVscGVycy5wczG1WFlz4zYSfvevQNmqIrURuTneJnNYJWtibayjRDmTlOW4YAoSuQaPEKBl7ZT/+3YDBMVDHtmbWpXLEkH0ge6vL7w/OyHwcb0/JtOZN/LUE37mTOZZLEhKZUBovCIxjRg8hZkg6yyJYMMmFDLb/UZ5zgTZhjJIckn8gMabMN4QGTDiU0l5snFPtJCLoTeYj2aL0XRSylkEWbIVJFyTGUri1H8QII9c/jr8445kSSJJkhGR3z+wXQ9/TlCPUJAY3lACGoAwI2DWn/fHw8Vw
#Tj4zCvqziphSG7LW78g2SAQjWXEO8qgPIhNYEgl/ZG2u14LBX3YZPrKKobZZKJEQRCitB9fz+XCyuLv2hvMlSTO2Dp+QrXqJi97ygq1pzuWSrOFEQFhyi5I8lmwFVMk65MytEoH9PvevrxZLUDCiYaxFinATO2FMhJ8xFpMg3Cs+/L0/nl0NS+a/MOkUhml4zyyTDrAJU/mueBY31jCm95xN8ugq8R+sW+JUjXD28WSdx74Mk/gb3L8qDVKa0cgulbmZ4TOTLLPHgC8qk2zXve0UHHr7fQKg5Qe3nabxu/qUYEFG/YDYHeVAAqYwTNy6Ht1CEfx0FK4/AHcFoFtN7CIGyz2A
#SVvvcwBsEQUtiPWncsjNn8vl7XfLpfudRRxwYUGusOmEArFpOFel4kci4MnpKAaScNUMIxYjFBEVVscuz1F8j1Zdyz0tuT3XNa3YpynzjHgpD6VjhKlQi2gqSAFEhCeCqQU/gzkINLoTRDD0ogSEVdkbYxbGylgKYcyMrWrhsLR6xDoQCNaBU93MvEEuZBJN7//NfHl7/lXniELQzzoVfKgZX1M/nzyfnLx/KbVNkiwC2/8HzE1VhoEDl1mgzHdZkQBDKVRQqUWdh4ifRGkSg6+EWwuBA1Z+A/YrkC9AmRo4FljvxEb11ayB33IrYsGsvns3EpOc82n2JYAc5aXgFrvBpFsF
#iz40yAGiwpIvCG6suIssjOwuRJzyvW39Ex29tLr/P50U6Bt6VQPV/vQe/faxErBd+9O75RJegB9/ZbuP7j+63U8d61UWQF4F4EqjK1FMuPiuZShPyYDtWlHgB+pBhjVEWoeqbLvFuNijrWstjT01yhmH8lVJaQcNZNR2h3/llAu7EnzgoRtvJySLXE/JHQCsaRaKJAYvTbNVGFM+2sCJ2IAKSCoOYLUU51ST3DGnesVZ38ihtEdRlUxkLWi2YRIz3RgTFp6vBpkGNApPOBVkqET3sYEKqHfyECaUdSMj6RAA1MvafqVCSVNav8h3bzV9Uxulke4CgLiONKMTngbo2sriC/Jc
#wIdYViXllrylsvD40JmP+6LF7nj8N85y8MAvxVdT2RZh+3yN0Dkm4bQpYtlU+PSI0P3TczVEi2zTrnTldjQsntHEcflif/ymwq8ogaa7x5rvToaLff1THTfWOOxBoL/O0zTJahVSFUOcBtxW+2cwMQcmqNzfKn61ExcFUPeC1bS2SK7TlGXYTmUhjaVdg47V6kAsgLyx+jj0s0Qka+l+CeOffizbRcDoIM8yqO/YUFV8p9ldTQf9q7txf3A5mgxfyQ+aZ8rH0KeGMWsxHFz1PW/o3c2n08Vr9eNUCCbQ0C12Orm/jg8eULQVKgw2mE4+j355m8kGSbwONxWWq6LF/Fqrra/q
#1C4YZ1K3aQZ9RQcmYdhRHVmokiRuUcsBlSSg8MhhKljtyCoUFPBBM7aqw3XOouSRlYjVkbMArqP18AmW3jS17Gtwgfzem9GuFZg1Gj488dcWd1fbZa+zXSHvkc4aSg2rdgq+KnwVRmsachz3IHvcucMnn6VolPL9NoDmH6Ks2OaO4phl5bZWaaxwO0zx0shiCGFkKuthP9vkEeCoJG5NUGdqmld9OI33Hib3TG5xBBYxTDYBBAaMyCnT7kaorNBq8FAfXjQoKxqWP9Wk9gqUDijngkA8rJKtsAiLUrlzkpjv9qg1okl/NqrjEBJX8rDH4RCJwZMXhqCKwhJdh2DT3Td9qrGy
#LdDohx8u2D1PqHSbAmBuhTC5kbuU3dZSZn+1chawShzMrwLLM6ly0uukyY84YxbdswwaHCiLSvXz/VBnnDuH+hlGCA8IiCT1WPYY+tCSXHA+irDQ2Kci4Fuahu6K89MeGQQ085gEaB3hUGx0r+PQT1asR4ZP1JdeyjjH26gPEEo5qwRemt/z0MexVsIXewJuMQBGEu9SR5c52Be7mfM8umaXACgOYvG3MYVeI4G6qdIOIkUD//OJdV6JR5NNv+khSKltXcoUoIVBsFcR8O2SjwlP3a0phBKlJmii2xh8FDDYxua5uA4rL9/EN/On0fB/yZ6vTZpHcmUHfZkLcPWxmHJMf2Ik
#E2fPkjTZn0Gr5QPERI/gnYi6eFxDI7jqqayiLgzKNSg8nAjAlFhDeuKMxnnq7qexQkW8rzu3v++RH3vkJ4w+g4gi+5yRPrrC1xWVqAvGjEQUmi8KzVeapDmn2JTJIhHSNW7AJ2zuoSBagqgwpJxAz+8/aB06D7pjNCCapizWp325glSmV/aX4lDTVyXKWpVCgnMbN7rQE6p7LZVJoDNzB9hAE2cjyffq3my/T4s/tLElTv9f44jEa+URWQ14Iphtit9JmceJPWFbR/fXJpcMzDXOGDIG19Fdlh3imEp0BSiC+QWSw23hwO6xUNPdNTVXzeANUwochaFUmTkX5qIcFEozlhJO
#d3iJvg2gjOmRA3dQgFcA/jW3ci/23Z/hLXrwc5KZC92/1YIbvvXgrFzIFnrDPhQtauGYl6+v9KkAeG0SfX1azJRKLcjlOgsJxKVV7IeB/NhO7GUrF04tBQ5c8/wrCWNHRb29/1mZcNHcQi1W9Kia5cAwd4RRjRoo/wtQSwMEFAAAAAgAAACcXTog3rvmAQAApAMAADAAAABTY3JpcHRzL0hlbHBlcnMvUmVtb3ZlLUZhbHNlU3dpdGNoUGFyYW1ldGVycy5wczFtUstu3DAMvPsriKwPa2CtDyjaom0egBE0MeJeimAPik3HQvRwJXm3RpF/LyVt7G1QHQQRIjnDGX7cZECH
#NT/v7uumamIUzgMqc0AH7ih8O8DILVfo0TrwA/dwRIuAv0cpWuHlTP/OYQfcQd5z6RB6axTwtQ5aIyW2XhjNsoR5dd1cPlT1j+r+boGtDXVuBpQSXhBHB1z/B6ZsIqsPJyyhIa+bb2bSXb3w3MHT5IksgkXnwfTx7VorRr/AeYvcO8AD2pkA5zDAhcVfE5Vgd8GSDEI/h2JCohQHir+QMO84POHAD5gwiEFoJJGH0hUs/CU5zeR3cBwEPQXNKJ2hiGQd+DiidhSgPuNLI0g+6ZY4gPAOZR/6804JLZy33BvLss3nrKecoPDJvfImUEs8V2HgT2QUnYHtwu5xydh+57oLPedi
#v343M0mi2OVio2PVlYgvbud9vgLEmiKZvIFrPSkkiiQJ7cA4vzkRpNyFMUKwLkfQQ5lO9IJ8FtqJLokqjRljx96QZ6TbNtdBZ/L+y/YMnN1S36I4DRlOfuByQvgEZ1mPsXifLUmip4YpsSQGb9OSEvwZFWrPvk7eKB73952ieyhJMCi18ScwVrmato7KzolEMnqi1f6HC0tmpXmKJfs1S/dr9hdQSwMEFAAAAAgAAACcXQWx0yfzHAAAknYAACsAAABTY3JpcHRzL0hlbHBlcnMvUmVzb2x2ZS1Vc2VyUHJvZmlsZVBhdGgucHMx3T1rbxvJkd/9KxqyAJIXcWJvEODOjpKl
#Xhvd6hVRjhFYzqJJNsWJhjPc6aFkZs///aqq3/PiUN7FAUdg1xJnurq6ut5V3frT61cMPtH4H1fXN+PzMf2Gn6ssX/Ik/rdgnK2lyIcpXwomizxOH9g8y1mSZY/rFePpjE2z5YrnsczS6JUCd3I6Pr49v7k7v76yEMcwdiXZv0WeDZ/jWbFg0wXPpYaQJHwlhWTPi7gQcsWnMFkG38ulKOIpi9PVurCgZvF8LnKRTmHALEt7BZvkgj/Cz88poCj4UqMnI3YrinWeStbrEdqThKePCpxB9mZ0O7o8vTu9ZX/nyVrYWW75s1q6XK9WSSxmjGhQZCw1xDEgrj/c3Xy4c9Qbb2Qh
#ltGYyPXq9Z9fzdfptIiz1NF1+AFAXxCWNC37hUYDIfmybwF9UhT/vO9QG6g54znrm6fv3p3Lq3WSXOcfkXxjJF9fDRkMNGD85EQLIAV981UB2rermbFDpkaxYS5WCW5C79P9+rs3b46G9M/J/frs9Ozsc+/AACmNdr9Fd3m87A88SPfydziOqYEaF2/EK0AIVzVMs4LtyymwS/HuVsgseRIzpNY4nh3z6UKYJbW9A8h8/8tXBPmnJhY/lVO+Qv72uFryuWBiORGzGX4Vp/D4498umITfEjH8eZ0VsNAEiJzzpI3bT7L1JAH2VLBgjILACIJ8z57jYpGtC1YsYqlFTLHXNEsL
#HqfINwYWByxWGWCZrRb4wjqZaYYv4HdEbx4ngNE2hlbsiAwsaOm7c68i2fDjz4mG9QKm3U+BU9lQ/Kx5bSuDGk4pceZeb+8A/tfba9/kL0XOpwVRKsmmPFFUluJhKdKCzfNsCeQH6sp4kmxAgyyB+LDPwJJzFPl4Bq/FxaZtr2/FbI2q6OT6cnR+dU97CbyE/36vACLNEYMJzwENwecHyA+wiFWewd65LZpnyQxG4yuSpeIJfp7yPN/QaA1rlYt5/GU3zYaicQULtxN9sAxXLHjBlnzDJqKy/N055AdRDC+QzmbGsaZ0O6cE+A0qigkfgUQ3K8+h+ieEs11FhjNs15WKf4NB
#0bESWNnv3ffqIGxFul8GyYYS7E0BGhMgfhq+/TzojsP3vzYOAPDTmxCDquomkreJoRIRVKZx+ofvfjoGj2ENGkvz0Yli7CdCBUSFsytRHJ1fj1nCJ6JVz7bB00x9cjUeymIDyrcvooeINGwmswjclsF7CwilCkRCwbu6UyA0JCII+ilzDqprwqePRqDncS4LnEFhaqGh74JmCPT+eg7SCtpBFoCOtiP0MuujhoiOr6/ursfXB+BVOA+HnviIOnHHaYGnl0sArijG5TBGz0mAnUjALsw2jDtMlN1RhGRnsACpVoCmDjReP82AUMV0MSAtcva3kysJBu7RqYpplq98XGCmTIpw
#ixggoBdSVT7gSCk6WpCK6UCTZzna08mmbR93V0LaIRgiinEmvU1s10IhokYNGWJ30T8hhO0KSMPernkKsAHuldfsRrErMsO/sjgVs6G2DqAFCo6mJXvSz5XZG48umVxwcJE9KH2PNIeHsIOXQOHT2yvYuMF7ph6ibsnBP1eK1QgVWfHIgtqf6p3TmnpfpE/vfHDuzbRQcM81ohJdtT7ajeN4ab5kw+OES0nQQpFkw+sVOF+4z3fxUoAPNRZT9kc2PM3zLB8pBhgX2Yr9j52TFMUCIobh9eRfYlp4lDQfcjrb9+onTxuAXwv6oAIleIcNYV9Y7+P17Y8/3F5/uOl1HhNQMxjw
#VTNlLSXJAa9Qt40Muyw75IMB+1qCPBYJwDSgh2ekGd/aV5xnX0EbyVKDOVi1NTgOw4eCvRmUtqzr2rdh9fVVgGADbh2oVB7o80oFefQ6r/SATmqlBXoA2RK5HVl//gp2+DEW3n8x5MNX4U/q/1O0I4GaQnsDSijP1g8LtJloi5XBADc3fiIxjirejdaKnlsThW7NPjrIXSjXt8CcUxV5Hs0ORMMpK8QyhMKHFZIEzpJGo9VLOhEg80vUAGDMQXX7+nsJ7gQ+AUOrFL5ylGaBiazzkI6VHwKcpsJl+CeDsBeNPUKHCAQkBU3+XBSgUJ2jsQ/eDtj5zO28QBWLoc1zlj8+wKau
#IlQoqcboANwP4/goP8X4CNo2hT5Sv9FMK1cEfCBwbTA6U0HSUAdHyqPa4hUcZRnsSRq4BXdCFsNLRcdzPd1/K1r+Ug5PUQvr9IIe4d4fF7wQP6bZc1pjtj9NYObPpbHhbEH2ZfskqNqKXAfSrYDxTdq0ulcDKsOb4F/UeBbW9Cg6wntbLXPotFUNcUnDWvKWZlJWIPwyuuF5cT3XmqqsRreRwhKtYUSZIs1u49D6dc6hK6OqkeyoGC8EfyL2Vhv2Hl5B0yrDECMRD3y6Uf45zBnVKJYu/NYemRGYGmlVcoabDE4jyOFqJdKZRLS0QOpshWzTPtepSSporaX1mLRwn3PM+JZh
#AmnCYEhHF+/ZI8gEpbEAY41iIgrUE5RdSZWTivSmzIaC5zzV0y/TZI0JOeBOq8ZIlz5lMUV4Uo8XYfaY4is0ExyzwVM+SV6QQENhulErPSPE1D6N1TqcFiJ71G9WWB3SujPD1uSLfxif3qr8VMfIZKZlbgia2MAaxpi1K7v2g4Cx3URoqsRyVWzQ9uQCZ5titIehpPhSqMw/bpdUWdCbY1L73AOmTB+fgU2MYTwvsvx9NQjXkXYQkPpBjh90H6gUL9mVwJ4MvGDGka5FYXji3ZmaW3ftNRsZphaYhbNL1LpGsfczpYBBYiipErCshoJRoODA5HM2iyVfTuKHtedskSbuvKmt
#WVntgKhsf3sqNl0vMXITtCJaCOz3UuJKwRVMMEtIPs1D/ASi1iXzeo0OkX4P6JbPOXr9sChTISr0FH3UDQfMJjYPLAitnXSaZgZhr9B4opJxqEmlZaZ5JuVQZut8KqxedsmW9XQqgBVNdn+SZxzQQ0hO1wC8eKY2w+qX7/sDl8Tdlsf3crcZE19WKEdxij87QtKyO+mnT58rGspkUS9xfccAHvEFwu6Y7Q9rQ9ujHAdgl8xtnVABOQNdOHVrAETEs4kHe5oSxxjX0vpl9INIITSZRhegcQwOivM/oYX47AGLRrNZgIqejtSWSXwfNufELaGDMpghQJeYxJtIpSRY+KXOJzRQ
#q2FBAdRQO52E0qKlK0uTDZnFDVrJXJRtO8j7MvKtkrZ3h+32cBdK+HAHg6ZUmbInpvjDVZBC3ifELX75RhYxGJlNLJKZ9ED5nggDFaFCNK7cpzkgtXEqRpcVPbOiHeqX7C2sqMRWX5lAtf9LIGUuLO84CaJUzU+Y7T0DyIDwHr0WBTTeC0fovDOQWiqe9+IQ8wFeEWBHgUPFF5AtXV/1uK8uE0GWyr6vbJWPHhGmOju6/u91kfRrADT8zWWlQhh1qDRIS4BNY5LEYyJj4SkoB6sO/kuqIucJ5sR1ZwNlxeNCKq+WWAc3nOTLd25y8YCu0eaAXCIwL0tRcECPDw6QqflsZvxg
#2Msiy3x+JDQ+gq06yZBqe01bXCo5RRcifSgWlJkLgdgnKqPnRpxC5IDv9MP3D9inwBYd204S4NfrfBanPDl/ADjimMuaRBrSZqykansqyMdnvJ4ouei/OWB1S6tf2GBQzz3tQmawrE21dRId/LxIfOzulUTIorSr+IR8XSFEBzHCT4MoWay2TFnNPgYuqQf2LhvlOd+Ad1VJBX9I45/X7VVLjL9sKo6XQlTtwcYu9LRNHFsKlmQaTeBjwU2yyQHm1uBfVxPEX968eQPfWwDec3pEcSnZsQVW03KwxgAY8Sn4owAfcxQgzBN47nm/8C5uXCHA3qnCnllmXEAER0qE7Dum4yhO
#sxPy6RQz9BYY0B1bsQQ1X4ECW6+iav4tsPZnQD3rA7V7l2oAvnhQfWhg1Dyy2Z1+q68xCBxXpQZveAH0TLXJ3rdZKLbXv4/2+59A9YovIPOqK8a+MBj8ZU8zpuFIhzwbqtzE3j9rAJhlDAYhBjDd/eyXP3wd/GW/vdslYNjiOau07kmmnSEVVkriCLWNbUw7grBmRRH7xg8yrKAp6wKcgmE+6CmKduB1ipZcdCSkRBebAn9MB2FNHKUU4SMKUvXjuOBNUUGShZQL7lk+TtxM3GmiMC1SyPkOgmHWOGfj8xOpnzgj+NGGZVifl7obDPSD51VRJI4RJgTYKutAuSInkS7Kc7Gd
#9oRt+R/QQulYCo4vgq/Y3KQzspBVuWrtx3uq2VI0jz5yYZ6YZkDptuG7Zs+DyLBjT8+oRWCPfLHbHvVZkDrY6fb2UV2I6LLDXXM4/uSgp79lbmfhbWRlGfGd4UDLdtiioZNCYTIH+JDHCWYiBy6vs1Pq0HN9Rjs1WI3qQBztBOKoTJZ+gI1yVDzgTSH9yDYQNOUtKsgPyjCOdoZxpJnWuWW85I+NfEK71yal147KThIZG24ctToXKizZ+J99GdNGmlKGbon1Mw3VHSwDOOoG4KgCoOoYlgsf/gcjIdeBSI6UxI5HiNBRZUnMHyMvP1IRrKDwiBwQ34HxP1XpakeOCE0EU/EK
#Lh3Nu4GjHlHEiUSpAoAVpGydKgQx/FfracKbFLGI0ThXQOk5lfD2A117Lv9mcwp1+6jU0U5jjgbNkar6f+C+KIK2OR4j8FOWqwJtLPoAWbIm/fQUc3Z1p607sC1PZaLT0M3OxmUGNo+vC3BnY/AP4ieVLB7+GYGrzOt75ZLmikmNM00ShtrQgjKdB1i6nPF8Bgw2XeeoU0c35155R1UlAeE56NN1m3W1oK+0QTWLekEx6C7fDLWcgYgdba4KQ6ndm2W7m69ag4Tr93e+VBROLWaHLmLXpIxuYNJpvOJJZLcaUEjFszenl3SI1UEBAzG6MwTst0A2X51Tsh/YOi81cCDcpuYM
#eBSFGfTtTStUX1oA1yQqE6PKs3UFWEW7FwgHf0Df1m9N1544w/TNhMvWOFJlNWWYXGb9YrPCRow5l8XggEpl0tbKVLke3xuVIrfj80sqP6g4EaJA0MXYgZFaB4NNl0CKoiwyQHrTP9pBZk6/YCs+6UiA7hRmNveIQDnWb5YlIonyPl4oTdT3kC2X1ABG0h6SOuxziDEgSjbYsRSn4aGGqrV+XQLFdXj1HCezKagpiLqfFzFwpTrrISlxAVFTRnEdEihMg5kIyEE8LCMb6v+6bslya+D+T5HuSEQLaEdW86c10yt7Wvk+AgloazerHVASXSe44U91nsZrZvaDTm2JL4U5tkbF
#ZPGwiSoqoU79qeMyM0uDw+pBmNoDCP7g47BBthFAc+OsOuSDeVqij5bhwzuIY9jo6oT1EfRhr4xtj13fsjOQtZbHx3yFnOCe+tjeV4YMXGrY7pkzEFsbhjwNhB2ZtCqzujrGbOjhDPV/GY+QBY2xqWHAMvN5r/4f2QuvJcevSRlVydGQUKpQ6WBKccTF9vSbU5HkA27Qr2/XjWOd5RjUiYWJ2nYz2whz0M3oO3di4CmB+l2ocWTaSIzFXSIwUVZnPDGycK0omInCN3TKkEaYYgt7FJstNuqSp/xBYKkuGq0LiL/J7b0ZH68l/KZ5GfsEwHaAwb7h8BOyrEsVNjUOISanqduL
#/ZX7nsAcst6tRvTdu7/+ePqPny6uj0cXP12Ojv96fnV6P74+u/s4uj29v4wxQZfNi3uTlb66uz9e55g5+zs4FzDxvTdprxTwgl/1o6DuHt2/vwD7dU69fBfqhCShU8Gv3XKGxVuD2KMQK8zOzfgSyDqzSWpBhOCS/QmE4s/RhD9W3ELAEemOyCmDhqdbWO8/8OUexntTYyS8Ml3VaO/HOLMmMC4XVwrUWYm82OgMR7BsO7VaNM3d0+Q8N7B6Lf2S7cbNYF3z+vZgwK5l0ESA/ZVaqZHP0/QpzrMUGRoz1tR14n33d57H6CdKH7ZTKCHff/4+XMpYxQTVvQre0qQnxIIHXna9
#Sx1wjH3gQ7UpF9hHThCrjZvtKnpK52tIF2/RFQuIYNs8+Qvw1YcYF+QFWwhQgrKIp+9MQ5dp0q5UngrMtmssnPIBbFSjIkbMXrCB8S5FtxHmLAQ54j60Z0yz4zosqAzb0FE/8bAhNGLjx3jl9c9R+gaUppfvSDI6Z2xh+a7rAXZJLVQHHigajr35pgRRii5My2XQY4WJog6xxlFQkUNrWUNEh8skm5SKb98ag5wBMX1+2D0K0TatVvW7szclt31LkW3oCQt4+H5hqpomCs74tByg0tWqA7avN1LHIHv7/VqnY4j/g9nRFdjzT7sesO8CwLqm7AF1qa6Oa3TfuvUFAHWB0LRo
#OjXgrX0MshlERj7dqMOqlmT1jitofNKexnag+tuibIh+QYcz5g9KndXgtOiyHmqBIKYGomkZJonQYq0Fok033S1y6uNCQQyTswSDnCXCZ0Ht7BYkDMR7DRLpdAB6pfBV4Ss01RoG8e2TgJh3IqacDn0EyCq3lifPfONKib6Xi+424vDOPySPFUN4CZswgRLksZDLbH0+eMGHpi4C0GoqPFTTXcmQSqa96qQ8IvZR94lawh2U98+khIC/RTI/QNPO001Ue9wV+Og6Vex8M33Jgfudm/OMJMHM6hhn6HwFTXmomxoTnk4494JR9xbRPc+/6QanHEl7sNSq63Ietr6Eu3pjuBSX
#5vXfkAaO6zVzUF2LpQuLA1oN9TUfkilo0dirJ7tuGjdehbPq3Wbl404rVl4FnuN5oZqw9uyIaO8bW7BqvFDPe79z7S1ek5v2Dhq8AjTBconaBQ8DlF0ER1v9hXb7WuxMlcBAV1XA1p0dlszUDoWF4VKaCzvvVFnOTYrv9ru09gZjWrNpuqNzF/NW5Yg6Mx6KpV59eSurTrpxzC0F34Ozioc34bt+HT2CTXEdqmo8edxfB9Vik385jC923gHgt4FYLYWUEGOgh3GJ3SbUgov+qlXFM9azy++BcfKOEXpB/jtYRjijWh5ZVIaXFQ0iVPq2vVfX99ThCseyLapGHWnxU9t7JflQ
#hypB46vzBfoYGLr2Dynev0W4TrkMq1rPVmzrEw0UVGKUks90Mca8f55Sk4o9RX/6BZPPMck7FW00dQew/BH1GmRry3xIEw1glD+scVb4qlTn+dq+nSAAb+tqUP67n958thIbtlL5WrQxNdjmTR1neEfYGhPqxlrrHhl9MIllBK3NLTpaY6JPWofg97pM/nuNP7E6HYVVu6kuKQNLQ6eehd/OB5uJB3XwH/JpgNvoVo8uMc6V61Gq9B6Gw3ztZ67LUmlEdChMkac61ltPdXwpoMIo+ldIioXXpYlno9Yp/Xyst6ibc9PQeIQJt+qT8lLDIKwlg+GVBarpf9M/oZ/5++DzCjwu
#z78tAWFzxJ63OFW5O3uoW6eGpeej+mmF4LKoevdf69TnBbi2a337jD5Hngoxw04HXVOxNSuuyuhU4ou9Cy98c2/CB92CSIxbF/xbLKlTFYTIQjNHPKuLLh8cc9xs23laHHjdIBdUZ7fNsNv5z0tdaLhR0LZn4UO0q4er7PNO7VchtF1OWtmRL2kh0DQ8N6f1WhsJdNbXvAyYAeF0YrpfKvy76+RKUzQVeiyiHrL4eU2JLQhz86d4Kn4//sf47vTS7HUMIoN9eH69wD8yqueGzdT1vEO3fyW8IqpshlVNWkkFxpBS673x8O3wj8O3/4nGV//8X+7n7970Gq+laF7qLRgdc4ra
#NC1xe6knaA7hjTSYaS1HO9u8PO386Zy1O36MjlGQYdYDL3Y/LefhU42a2tm5ZtKBuXugBp9yF6KTgQaSlzexklbG/2+/KIXyt9gDMvNaRl5WTiydYnDaTmLDs1LaOmsCKvvmGGuJKkjDw/41Lfx1TWYvzm66UDS4SE+dO6959n2v/ZSxS5YFah2NIDYTtDW5e2f3aFjfq74esKjuYsdB2IjmvLpM5diTjUqPa6/1gEp8sbnaUdlie9Ir4bBRQMIiYtcuORUm+SYZNZN7mUCd6eLeHvKwn+id52wKP69fjYiYalOcRbWZP5Xks9BszmqdJmgWEbJyRJYIZzfbXOs5VdJq7FJd
#P6aOcwf7E27Myy+NMx5bPUff4O94TU//ElsKiyzfDD53TK/Znl/PY/zVr7SsTNLJWLtCqzsRZEr0tJGa+/Gch4vuKnP5SaZeVLoPs3b9ldCZ/a7mRe+83tvqZZgt1wB/qsL6XEePHUH4KOybIFK5+YhRl1bc6j4F9uCKFMTDGoUGc5QHofuMQk/SGLrQO2VIqyh4FkqlbirZttIa6w8YlKtDK+foHjZ5wEPnxDbgZT605Q4kpZ28GWzWqT4r3rb82r6yEiG0sLjDGk4Ro+pMucmYRCEN1NltosA37E1AAwPSOxvur7+tI7IzFTyOxDI1U2Xqd85t1IFnmApwa/eThAZVj5Ua
#kC2XTjuga/XYNdpjuhGGEFN3iahar5IffWXBXLdMke3UomVPwlnUPdkm3HfUE6jgfPUQprK8Jy9xabhKSRrSm+xVXy2WkjvU2NB6Kf/5yfBRbMjL1O0K2Hys77XtB134A3RLhrNYPhJcnHjiO7ixtAdFZzrt6YRDHS011axqq5qF0p+JRBQu4X9Qc3XQQPlRNJuayGtFsJAw6wsRm2pLgP/QSXAlRj2imofQTIH+r+/OlXmkrhEaWyrW6Wwn5yY8c2s2McYM8M/rON96B/fOKTXfz9FC1p5V+3/q8uznWUb9aKXKZR+tmGoPIudE0fmE8rY9nEH2XAYiaCZyYzDcvbm9Pju/
#OMWvc3uRSk3NscsVrHTbasMB9hZ3TEWvvRMx5+uk6NWfRzNkoGNpliZ1h9K8k4W6e8pvd7Nw6OHdZiWYjtpEXnvzQaV06G2O+ezPFO5hrtTbITurXWUF7SaEa0DXod7cr95vyk632isbYOjMlT9/DU4drhRp5PC1TT63HOerehqOozSAwIuX8cx0l+rt2PtNuk3vzeyuYFZtymzb3xKitZdvGKt3vntvZ0CEF3R3+kvooAMqmNbKFC1KXQkmZjcv7eCszlU7URvxAxw6ilWJn79VvAz3hxLmI1a/rG0XnnQ/fQJerXfk4cb4yPq4QFQnyzV9x0sXLblulE6HLMyM5pDFHrh7
#hz1DmN5elTtDilgP1QA6rMHmRQYtomhEiWWNaStf0224rYKQuvKs0SSFb7tJO9uo35QVG9FrP5zbwm9ew1jg/VYTfQ0Hn3yt3/1Y8UtzTmWrZP56hY4KVK+g1H96Az1rlUyFLzdeG5FLi6j86z76+jPn2dX3z7KzLD8FDyho69QtKuWT/dtdpF/ZPWrvqlLHKOkKdFUF1dHaNFsus5R6Rd6rK0rwqhW2TlOB2REOy5awVUHZyt+5Fu+qJR9BLOORHMngutuqE7SLbM37Hej12zlkFXwG9XtCaYe6VD1dgci8CxPpeuP3tBPhxaAeNKS71Ne85hhw2ztuMFR9zpHzg2SF2Yju
#Wbn6OyQcz0/xDMb2sz2OrU8gWJ1icLjD+R7/s4WPcP7IHGMMmKhbo5wCUG6Ra9dc5c9vyGbB8r7VL8FP080b1VIj5fIQfdxL3cVTD7f2cohdjjNSwqpf+jtpN8f048A74Ii/d7lETfWUY8U6bI23h/hQMVJjChi/srXxO8CnC+q88hrIbZ7nLuz9k5WLs9TFvZlPNr94FvYO0vKC4l0pEUad/RZQucPfZbDsn5MLioBhkgpfwsssyh0o1ohb5vzVMz9dyyD11Y8di1E+O9qSUeXvT/7zPqIjJjWd4XtB2Ny1s7jfElXbdTm3qtQrW2po1LnskHhbNblqBd37kNIdDYXqxUIu
#8s8OAM8RvbyWWHU36GqlrlZDCtPdo8vsSedu7YU1ETtWt57RLeToShAbab1hDv7gn86MH1L6g5nSu+0mg9hEJWvpmCb2VBla120a6JH/BVBLAwQUAAAACAAAAJxd6aGnDhsFAACuEQAAKgAAAFNjcmlwdHMvSGVscGVycy9UZXN0LUNvbmZpZ0NvbnNpc3RlbmN5LnBzMcVXbW/iOBD+3l8xopUCEqClH1e3p/Zobw/dbUGF7upU8cGEofg2sbO2025U8d9vbOeFQOj2ZU/HpxCPZ5555vFk/MvxEdCvP/37ajyZjqbun/19ZhFfMoMazJoZYBBKseJ3qWKGSwErHiFwDdqo
#NDT0Nooya6K5NigMLHAlFVkYa8SSJOK47B/5WBeX0+H1aDIbja/KcNdIToSGE5FGETysUVBc3AlKru4trC5IWlQPXCMBIwhc3MESdaj4wj7SYul4xZU2kCi5iDCGlUzFsg83GpewyGBBflyc4V8jYGIJH29GwONEKtrCzJqSl6DwHwwpD+Fil449NF1kykQGGo2h+JSwfVFPenwzm9zMKn6nGREV96cOfH877/0UBaBSUkGMWrM77B8d/3q0SkXoSJmhNr2hAzMs+A8zeHSREqZY3D7xyx0Pha+g3RPSQPE6t7U/5coAH9H0ZooJHXnie39iBoE3v4wTk43VjVDIloxYDdzu
#TbPz/mdUmly8MMgnrjXxkm9+OsJ5kmjo2erVXs8ekH1tWrjAJJJZTCp9IagrOXLSsElfMMP2YPki9gTWsG1HcVY13FxbbLdexHMPt9EiF8xQRhG6yuv+6FKkMSqLZ74d5Zn5WPefUm1+Q69CHZQeNtX5IXGzcE2wSdB0COCslkBnN67L0JruZLZr93aMdZyb7WJUoENqYXdSZVcsRo8+8MIIuhBUSghqeZS74ENZi5qnej191fFbtY+c2f5AzSDFAlNpXjonhrYKT+e7tvQfFf1SUEB0nP7B7tFmcy6W1O1TDKD3u1QxM+eKethZnbzOk9rIO1+uj5KGJnH4s5hveKUq3p5E
#PRFX9DXTTiUffJmKlFyVmupwwd0TU5mtQ5kSGQnDuNDtwLoLOrABjKiNP8JWfyiMJ9Pxwn5e+hMlE1SGsrr1++YN+FyGPxGgZ+wVCP3GXYhVeQsurarLNx69E3rh3Bvt9kCyKP68fz/SV4RprL6sucFpwkJs17bviex/0lCtAZ1EUn5NEyrV2eNmpyXVz8r+R2nve1EW2n0barnvpJ6Hva0ZzW0XK164/A5gphJNQ6qxtfeOSqkQb+2AevE1xpLmE2c2Ekv8HnTKvTRUqUNb7doUc2kWG93OYziHiIYW0Cmxw0jKgznY0ULbP3Y2M/jdQGvQ6sIiNbBiPNJA9aRg5ZiYj2zU
#cu9JodqOnTS4MaBOuUDlEeoSswVpdV59t4vM96jP+WxOfe6PHlOKZfNK6rdcGNLtTGUTpjS2Wyc/8tOh3G4VruZbIDv5QalQW+dOM++6MOjC6Z7wnyH6kR9iG2EcUEVKpTtMmy3sQdYaqv4Kzpq8VIyV8HLCKrg/ka8GCM1sHUNrmCplb0AWCEgRZS1ocwdo0LE3GPvKz/ik0Tu0Uz48cLqHlDtttHLTu86+TItOsKUNmj4Gu3UoG687mXvsIPl+OSMOwDV+S7lCnSO2/mdMUTKHafHrDayc/oCVsXuucTJ4NienL+Zk8FZOHN5nMPKFspOpvVkLatJdf91dM3FHV+4HmUZ0
#QS0vkbab2XUWhnSBNf5KrlLhG6S99yb2gkojAKMLp/c/toy63klJFq3Q3cbzgMz3XVqlOzxWMW26FJJOpG2hMVtij75kUmC/Yn2Ls13lnciCAOGnqfIgj7cXgnm1gxeD187evQG53WTgPmmzLMHi9rRn4zrMQspo3mkQA69GlSenjlbdces1/aSkoFBLSUezTHKXvu9ujv4FUEsDBBQAAAAIAAAAnF0++MTvKwEAAGoCAAAtAAAAU2NyaXB0cy9IZWxwZXJzL1Rlc3QtTW9kZXJuU3RhbmRieVN1cHBvcnQucHMxbVHLbsIwELznK0YUCWhJClckTqhVL72QVr304jobYjXY
#dL0RRSj/3rygvPZgeb07s96ZOywy0t8wKSQzHmulM2MJvthsHItHPMGrS4gtYlE2+dph47bE8KKEIixJCrYewgXVJNftFWlHRskYqco9wUlGvDWeoiAtrBbjLN7IS9hiO2jcwrAPUEVfu8IK5pgETS686yp1+K0RnSFc0op+MWz+qNMVHtXopKuOwWxw8XLC/jDH9KxWBufgYXQfT6L9dFx+jka3iCoNhh1ZSD+YXo4/BDfCoV8Ld9VQBrez9taeWtUL/5N/sBEKX5wX9J6YHc/wbtVXThAH3ZicOr5hUOfOGEfRtFuvq1pllskp6SF8dkwrrpZKFi6vSJaUHOdeLdJJdnhv
#HA/K4A9QSwMEFAAAAAgAAACcXcAou1WQAwAAgwkAAC4AAABTY3JpcHRzL0hlbHBlcnMvVGVzdC1Qcm9maWxlUGF0aFJlZGlyZWN0ZWQucHMxvVVRj+I2EH7nV1i3SIC08AO210p0l62QugsC7qFaeDDOZOOesSPbOQ61+99vxgl2CHs9Vaqap9ixv/lm5psvH296DJ/J+o/nxXI9X4cVPRtw3rFjAb4AyzgruS+Y1E5mgKvK4WZpTS4VMOmYhUxaEB4ytj/h9z8rLbw0mhnL3OmwN0oKpqT+POnV8R5m6/vVfLmZL55jyNkXsCdfSP3K9qDMsYkzcDFSblSGgTHg0UrP97iF
#4XzBfTh5y5xhPOI5z3XGbVazFVwjzVJxAQwmrxO8BtKyaVk+cM+J6O9GcLX23MdAR4lJJ8CYlTcxY4JhoOALp+SdsLL0yDjQNSVYThccnnCAxbQwiWj3BYjPLtwPxUWyDKgEuLSg/ZlEVVI8+iq1UFVG9WlY39J2BLTgK4ux+t5W2JUcP56YySnCgWrGKX9uHcYzUvumFfQ8cqkcE8o4yO46OMhaJ5IIo41PQmg6M3AR61zQmv0tFTZAEBmM7omR9NQOAtoDYZW1dHJjA0nujI54JggQe6xDZPgqnacSDEMTuRDgHMtAS8hGZ3Utp6vp02wzW7Elkk5pVkrVaSAH3vTIRlW1
#xY0tvEzkDL34tFl+2qQ5WZ+ch8PkV2MUcN27+aWXn1VCIzRe1gUiHqs0JH+F+1gOfhhGqJclrcGDHT6Rcr2xp9EufXbeYuK7fsxpVHPCTg/DJhtjhQ7ci4INttuG/3Y7GDXxkkjq3obNtxqkLyobVPczSwGOBZVoGL+Nu+DD7fbv/ugigEcBpxU9N+ypwls5x0o1nfwN/HiOdfsJl2QfFcptD9h/aEZA4KlXuIChNF+acs8Xk0ektru7Q6Spx8LsKw8uMh2x8Z4mpnM+ncSbq3oYljQLow7ldyt1ft56128iFKYT7tn4R1PpbPZVQEmS2N22jzwENWCTr89dVXBaz06wusyA
#S7PQmqTkwt9leIn7bopvyRdaomjxJnnUlU8ZoG5T8du6OofIOTpgDzc/fvePU1hzdI1Z/B//m3uOdhD0V4OpU9Qgx1LVEgzee20Vyfrop5PET/0hs2wuN3Z54FnLSAUZP44Deu6ETRX+s/xV6hGxY7i6Y0tE6h0r/YERLnTI5kC55mdTdD90wLa5TR2eubA3VPF/43Avu2uPo7ZQU4b9MkWkPoST7fElm/gH5x2Hi22U7uyHZrAPg/aZwb8SXfjpCVOpjDWNCS3HtnzoDOYbTsQ3UEsDBBQAAAAIAAAAnF0mUGjauwIAAFEIAAAnAAAAU2NyaXB0cy9IZWxwZXJzL1Rlc3Qt
#VGFyZ2V0VXNlck5hbWUucHMx1VXbbtpAEH3nK0YJkm0J+ICoVKGUVKji0hhSVVFULfYYu7V3rb2E0oh/7+waG4hAbR+zD4jdmT3nzJyx/e66BbR64bfpbB6OQ7ez64HlWcw0KmBgFErOCoRESNApwhUry3wLUcr4mjK0AMYFBaRLvYIYy1xsC+QaNJNr1L1WRfNxFA7vx/PFeDZtmO7xB0aaeDhgUeotWKqO44mMlBbEonoKxIa7IPg6ZZoOnJbhPmnpqEWpM8Eb8IwrjSwOOlSGu2pvgsJnlCx3uApUyiQRMh7XSZtMp8AFFExHacbXkIuI0kspkizHzhF6hSdkjLKucbZc
#zJeLQyfn4dAoLYrZytZZYY+V6y/4KyFyEme1T/eVkUaZFQXGBF8aHVTKJqgUW1MCa4C1ZFzl5FEMiq6QzBhVJLOV/WtxnisPqR8gUZlcd0CZKCIkUgwJy3IjESjpJwa91vX7VmJ45NIXqHR34axrpL044pJJVviNhsdBnovN1OS5Hzy9Oh1ZN0On7CRYiX1q18guElTda3MhC1L0G+OGuA9ZAn6bEwl0OUJzMYCXw6a3oK75AewAc0VqwfNgV4Ha6zXrzc1YWbkz+TXNNIYli9A/wxoE+4LtkqiN5PB4auXT7SHDrtrUPrQTRhpOgkfVnGE7Sa2t7sMnJBf2Lltbup9xC95y
#/zg+NPa6TnsNyK5V/TbFOztrrokdami2g7M9b8IfoI38+WYZju6ng8noLXVltuH14YXeaLk9qqe9f75HvzJF76M+NG2bnwS6plZ9SXNFErlGH/DdFH/v3dH0bb8YupZkGI+kFHIcu8H2BsUqWxthVI3m2RHXqRSbWvJbaHxThgfdOwuuB3Kt4NZ3ozScTej9WI1T5xx7cHmQu/SZeeXTW5rIqdB3wvD4wjj+Xf6RdC3NQc4/qv5/xZXc1zZe8mzX2v0BUEsDBBQAAAAIAAAAnF2LG+U3agIAAFIFAAAqAAAAU2NyaXB0cy9IZWxwZXJzL1Rlc3QtVXNlclByb2ZpbGVFeGlz
#dHMucHMxjVRNb9swDL3nVxBNgDgHGzt3GLCiH4OBtemWbj2kwaDZtC1MljxJjhMU/e8jFSdzsBSrDrEjk0+Pj08cw0NlTedAaEBrjYVO+gp8hZBewfSi/inL1rTum0N7J2qcQlehBodrtEJBS9tulyKgsaaQCqESayQE6UBTxqhodeal0fCAzscMdL8LvN5I5x08j4BWI6yoIQrvvJbOW6nL1aTtTw5fZqPwkAVE+4Dz89TdtUrN7WMlPS4akWF0yJrNenxeFn1rNUwKodwO72WHN1HG/GobToAPcEhOHqyso/7MMXwXSubCI7gGM0nVZxWRzjxLIEohtfNBOGWyXhqun7Qq
#a9QeIt4BqeFqfnuR3j2FvyQ4Pz/mpiaAWbKnQwh7yYnRJ/Tx5+HeoseMD0GDEv5qdAyUpDrHzby40Ntoudg6j3WSzpN74StSkc5I9ZpLvKHecPwlleciUjAuEd69Scgx3JsO7aJCpcBbFNTf5QoEe0TlmbB5EM2xDNroWFHH2EcNcXDvIZdOKGU6lrEG3DRKZtKrbfJKRRDXwmcVTJdPy6fVavomjt5uB2Gh2ZdGe9x4UvorOqPWOLTp/uNprfc4TC7Wxh8DxtTf/xu1j076A7khR749Xc6gpIE6Bx/HEn/D9AoL0So/fQ3O2/YkWv89VPT2Alihhcz7G/MSfrPQoedjnj+S
#GwLafmnJb4XE/JpHT5pDzJz/HTrEnixBc6rH5PVoiUMcEuFsYWqkiaNL6PhadNbwK08q6jZvewOF1Hm4n+Hi5dJi5g15gb0HRX8Rh71NYMJMrzcZNjzAklt0TpQ4Oxva6bgxL6M/UEsDBBQAAAAIAAAAnF0M+crhagcAABcbAAAkAAAAU2NyaXB0cy9IZWxwZXJzL1VzZXItSGl2ZUhlbHBlcnMucHMxtVhbcxo3FH73r9CQnQITL5N22hen6ZRgUtM4wHhx3UziaQUrYGshkZXWxEn933sk7UXaC5C05SHxrs7lO/ejXSZsISPO0Jjs/BmOV0ReCxJfRPdkwJkkHyX6fILg
#t8Ux3nT0n+r3bqqeiSRx5w1mIZY8fujeFsdCxhFb3XqFyDGQnxYEfUr5bpxQ2rHZ+PwvspC3nmJI9Z9+sU4F/hzLKZbrgwoznjc8YbIEcc45vfVusOjTmODw4ZLjkIToBfKWmIpaSkPy8iFYxNFW5qSasnui//PIcgk2AsZcJ9BFS9TJwJydjYQCOolv1pEkwRYvSKdA2O2iz6h9TpY4obKNHhEBDfCqoECPRlVMZBIz8FswSITkm4nx7s+fc+RueBRe901OqF4EUZgiteOj0NjPvYy0AMbAGMCUyZrGfBlRouJzjDybvFGmFXNlhfWYk9jurglCTlcX8PI7m7ga88pLTf54
#AmFZZvV2RQSn9+T/rzkn9xiPN5hGn0hYifw4O/LVy0vO75Ltb5gmBPnmvzq5h9O2SaPK4hy6XMd8h9qGAiVAgphCteQxJPEqAg0PaA3+gSdwW6I9GAlENlv50Gun7jUmJkXqgFWZm5XaNJGyQz83vhFkbqPPuHRF+wBtr+V5OJL6XK5xQOua4TklSHJjJ9i7NQyQCpDYyh3S8lG7EXi713KcsnbK41ceMV//3QQOtcez62B41Tvvz9quFzozIqTh9i/B2hhTI8rSsd+2ZcRCxw4dWSzBHktG2YRIpC0vhakKrcn83vBDAn23k3fJU/QueBCSbHqBjsqAb6C4IsEZBG8ShxHD
#dLQCcWSABekWmWT1vMTtUbXxrfS+djszQMlI86hsShf5UM+pf/eXU4qp63jYo7rbqAaSRrh1lVbN2dnF6+HbP1Qsg/cZdyvnVKCa4ukKtfVZs6XTvDf86dCrn19qOs3tqIbXGgluJdbQ2tPAyf0a2mIs5AGvoaoMBU/GSS3O6kQwO0A3J3208/pL/Pg1/jvGb8f4y/JTsXtYx1UHaatLJA2eqRuMhvS/G4+eJcCZiUWZOxtkqaSPHHd5fVrlkoZYryxOS/uqsj3ciEuFewyUf5WFtreOy8NOdSW1Nsw69z8vbY0OjbMhdhsT22a5OJTkNc3gcBPYn+I/PtGEveDteDINRkHO
#dpUwgTAShmNO+eIO7dZqxsk1KS1AfAmUemrC/mMi3TMx7J0Pg8HVaDobTcb23i60FM2csBAY1aOS0BYoGJ2DJsLQDcxkvhNojQGJsTGVjiLZQxPgiXcR1LN6KeBdrgEYrFxNWwNS8yxhGTHCS8jPHY5DcQriBTdKFRDH6CWOqOihvv7D2rKNJGUx1B5ASrZ6j+AJGBNtCAjdRRDIFY7neEXQglNKTDdRODD67odnaCOgYYDZKGJoTuSOEFbc4BQZZ/RBQ6JYSI0giQlagd9UcAA8g7LvoZlaZ0RhgHbsAjNVknNSCsm0f9V/M5wNr1DDvWqWxgLkcZEKAzMZISDlFMHCl3lU
#L39AHabPmitdD6vqTPa9VF51dO14fKf3y4T10EhCci2ItrAfr5INYdIUpIpqJAWsajH4AqdnVTUuV65pslXOxxSZ+zw4XggIG+gth7wqcgq05Vatfn2VNlqQldCLtKHUSD7NbBAEqMLCCGW24sMR05JyDRtV/ObiofIBIqyyvlC2q9RGhn5yPZtezwLH0zyR20Sqeq3a/OSnYt6N2D2/I/4NJLDbef+nDy+H+DVQjfPWs7KokOCVUuWFGSeWCgHVuFjfenWh7Fo3kuo1rX72VCZOTTF525jcRzzRCp2rvrHoLButhtehMpBUiy0mZXHrs5D2yhOgvBV7K8rnmJ5d9oPZ8PfR
#bDA5HwKGZ6XVeaXzB7UuXl+/9zqOhuIzTwu1SmfW0ILTv9Ekkf44m+Q5BCV6+DGSAx5q+20sJw6pvtY45D4j6FnZqFwqCWEgVoO2b1Pz7QfbmIqGHIytpQ5KTfpU+CpMj5U35oJWKz29sb7SQ0j1Fh2tyo21vSc8bdQh4FRoNCE5c2PS7bUOwHOfGoCW87L6GUotJw1yH4tEOKI+7NW4NldPnLIp133D1fEbZPeXSlupTRYL91FSTgqzl+qOT+0SP87y+sZSsthOR32X3x+dskeeoD5DfAsbRbHsgRSqlxW5hoUABv2CCIHuCNla88/k/ameV9nWw1bFIkS5GpcJS9T4NSJF
#r6RaDSux5rFM96OQA4vqfJnOnd4NEexZAoTCsjUnC02J0Rwv7mAZi+EmwmFZogTfp+N5A+M140yE+vTj6vU2+GNfSvUFT4CXv3cO1a7T8bA5htNvn6P8yQev2MzF0dOntZ3rmJZsEmqVLZqHGnND69XqjIjGBlymN5+WXB6ffEDP9BfGwmp4ZVutvkDNYRDd2SWR/d79MoDr6cDkQ6fbcH6DI/mKx1PCQsiZV6o8ok8kFjUMAfQ+6QcUkg/uSBGlkVmqhNqs97SuWuOaRsxNDJdYuEHpPdvuvmlQ3HtQe2+ISu3XhdBtNXZF8+/jyT9QSwMEFAAAAAgAAACcXZXQhTQrAgAA
#tgQAACgAAABTY3JpcHRzL0hlbHBlcnMvV2luZG93cy1CdWlsZEhlbHBlcnMucHMxdVNNb9pAEL3zK0bBEiBht2ekHggibdXSRIGGA6Bqscewjb3rzo5DUJT/nvX6AyPoHizN7Mybt2+eu/CInJMywHuEbS6TCFSebpFAxy5HuVJS7WApVaQPBl6QjNRqCJrAU3mSwGGPCiRDKJTSDFvbgyIKOnGuQral8BXZn+REqLhCuXWD3jpgj1dO/QKfXch0rC6K03XN3xnTB9IZEh+fRJIXEzJNbEBAKo0p+L24vChSjJRKJbhII5GmoeUowz340yIal6zmMrGEkuNEK1tpeyONBooX
#mDzLCI1pWHhhyf62YnqdU+/bj5+z0Xp+f7dYjh+n65kMSRsd87rW7tdiXenwVKrYg0kb+Zwf68wxeHffULB9wUmZJUlG3+JstUG4+a3ENkFg7cR3m6untrc6Aq/v/QmmryFmxZRgZt8pdji4aYDJGaLcbWu+jKG/koo3o9GCjg+CDPZXhsmKvDnTZwgrwnhTrnUwgLcGsSRSwp1Nee90ujDZY/hcrC9GYe+wZ2AmVSUUfIKZeK2D/rWnGYhJp3BXdpvgr9FqAGInpDJsYdu1gZ03rgfBQfJe5wyJTCUb5+y6nPeCQZa2eFb6YH1vI7YaM0aF2wqvWCdi2+8LNOxXPOb1/b1q
#mz4TJNL+yWBV9fCUcdUuHHSaBZQ/nI//mg7wm//QpV1bW3Qma83TCuu+oKWtL1QEbrde5cOEq/iyuo0di8RcBz/t6hJ8dwHeVP8PvP0Y65YPUEsDBBQAAAAIAAAAnF24AW59VAEAAM0CAAAlAAAAU2NyaXB0cy9UaHJlYWRpbmcvSW52b2tlLURvRXZlbnRzLnBzMZ1RzW7CMAy+9yks0UMrQR4AaYfBYOK0StvEYeKQtW4bUZwsP0UI8e5L0gFiJzbf7O9H9ucRFFqWaAwa4F0HCqkS1MC6WMJeUCX3sPMobzyeCVLOjkF7DuoxoC1ZDlbCFlGBbRHeVx40SpIRPSYjqJwO
#Zp2kZqIdUWikQs2t8ByQdFbZViOvGCy+nOh5h2SD76NSnSgjma2ol1ucPMlF71GT5SypHZUBg18YHBPwJWrIJiQtpKbUQtnpsxPreFIOR7+ndZrgFKlprfkO4QE+Xg/G4o4NPMPe4l5+bfYkjOK2bFEvA3cznRLus3yQk/PR3af2wrnTPkJ7nbEZNoKGK7LoGOoet0ILqYU9eNcZL7eNlo6q8Z8sXs7/mPv/f3qTzfGiD6W4vzdL6/xmmtZsLskKciG2tOadwRvCT74xmgtwuq42RB7bf4VYONPGT2SDU56ckm9QSwMEFAAAAAgAAACcXZsYv9SnAwAAAQkAACgAAABTY3Jp
#cHRzL1RocmVhZGluZy9JbnZva2UtTm9uQmxvY2tpbmcucHMxrVZLb9tGEL7rVwwioSWDkJAvOQgwYMc2EgNpUoQpfBB0WJMjaityl90dmjUK9bd3dpeUqAfSS3gRuTuvb+abGU3hW6ssCLC5kQ09VzrfglR88CzybWl0qwr4XXdosg1WFRiWbkSO0G1khbBFbKQqgTYIfzyCQdtoZeULppMpPCr4yIe1LvCdl+i02QL+jXlLaEE7LxYbYQQh3xsUBQh21xvrT5q2bizUaK0oWSv69/183di4d3D3eexgDMJFCoU0mFP16iA5gbw1BhWxW2ulVulk3aqc+I1tvegtJl+0+uDU
#Hah/JsCPi6+O/Kt7liMfq1nmP7zGu4OIfv6TvS5Xq9mtKduaHX6WluAabqJ4JCYVrWbfZY26pQxzrQrLMnMvEE/8z3QPEDpJGxYECgoLB3CML2mMzhmW15NriBKlCWYh3MXHVj5JVegOEpfiU7cJ/gXzuEfsHoPUGgXRLzDGCDdjQLGX3oVIZ40Lftk4qlhHldVicccFJIyCHJnXkf2ZaplN104tvS2K4CMa+0q/64wM1yGK473aWrPJfAPRTJjSFfUow2MAF5wMol75YLMH4BU2nBymdVD5gKVUgRdRfBByuT1L66nr6Z76C89gR+g9h0PvdEISwzuO2JJuOkEM8To4Oi1U
#Sb5QsMxeLWGd3ktRKm1J5jbNBmXOfUbC0Bfsohh2gJVF1gn5GOF1TwimZ0vAnz7aO103FRIWp8AOGdhHGhi1/04fKtFYLLiAJKpD4HjKukumeyp5KFF88ZrnAtP4zdcGeXC41nUdUYDrDbEmNGfktuH3zZm13dlJPwXu9cMLE8We3fusJlnFYw+S32RVyd44XL0/Et5Nzt9CFU5octTfh+YOM6xVJCvIQy0cVG0GkSMzh3bvC3hrX1X+xAT7FL7d61eFZ3R6C1fz+Ty+VIkfVOHnVGB3sQN5hbQV9R34oIq+/3pgozacQtaatVtFSquEvdZSCddQgMZoY8EILk7BQ8LKAv30
#3y8vq117Jj7vekBhR6YjTMsU1oJbg3dS0/A8rPWLqJizhVa/kr8Cy9fKTd/k2LzbihYk8Y7rVAhnZNsSz7CaNQSBZBFWNR2HysPc5sIULpMK7iWvUst7dFxjl5NPonjwAE+LdpiNQyBezk9JX0vnlnPqDi8V/MlIwiTohJ9vXDbDrX1k7/9r6CMNdUzv+A8E7dfLsFaGQfRjjauxRrhdzlcjtf7uZtAdFpLPBrOhqo5WDiehz2o0SO4m/wFQSwMEFAAAAAgAAACcXQhdjmQiJQAAjJEAABAAAABXaW4xMURlYmxvYXQucHMx7T3bcttGls+rr+hlVENyQlCWvZmZdSqV0LrY
#mpEtlSjFNWtrsiDQJDEGAQwASuYk/rJ92E/aX9hz6QYaDYAEnUl2HlZViSWgr6fPvc85+J//+u93Jys/lPmLIPKDaDGYrpMkTvNsuozXoX+dxp7MsuH9QeKm7koMDgT8vMseg9xb3h+eXF6Mqk+mQSij3H64yZJUJvppnsJE94eX8eLazZf2UzdarN2FtB7fZTJVjyZh4GaD/pv4Rma5m+ZnH5MwTmXah1VWp/0QJPqlamst7CSVbi7xHbS5joP6ymGIG7kIYBmbF673YZ1YDW7W0amcu+swz9rfXAa5rL+dug/Sn8o8hw1m1nZP4mgeLKyHkySx28GjG7mKH9zw1k0X0l4+
#vZNmv8qLl+4KRml9/eq64dV5nHqS35/5C3tbp0HmzkJ5+v1N8wuYUb5w04sol4vUzYM4stqdRdjsLSBj/JhN3cifxR+3NlnPsk2WyxWs6zKI1nZjNe+tDOVKwiG2rFfOZeTLdOquklDCmKsgy+qLU63P3SyfIjbVsEE1QMBsbaBensrQbVnRiyAPY++DTCfrPD6LvHSTNEBLNX4dw9ojGBTAtXkj88c4/QAH2zZ3nAJ9TWWUtZzeXeIDVUymk2vr/XUqH4C61XtY2I2cxbGNdBqmafAgU25rI1EB9hDbbK5gb6vg7034ULR8CDyaElDyNH6Mwtj12yDXtvM3cR7MA4+maVkR
#AgdA46becrpeLIAxtLc9ldmHPE6mSZyHwWJpg+FV4NeaXHgtCL9jLDXjJWBE5qVSRrdBjTD1DnYtGwYhCExlijBtaXUO5PV6w2BvR/KJ39IdeeUijdeR38BCdJsUGOALOMgtu53Sblt2qljns9991boO3eZVvLK3AQLuEc7Il9F5HAL92CPg+z9FgGrnINLOPjYe7zoJA8Lz5kN10w9Imi0sKXWjDKSqjLwWHjCJglUjst662YeZm4IgXESXcl6TavFqFkSyaPXobrJR2+u3SwDAOgxbG7wBmk+bZ3j9esccRYP2WYomTfMULxGMk0r3yqvXbhBNvBwPoq0zv62fIRP77WxU
#PXl+jPTa8urSncmw5d2L+CO8qc+F63kI5OMWoXAjvXi1QmHUwt6oFYCC6MqY3Hh8Ahx3EYOsa379Mg38lleXoOhsmfZ6GUcSpOyHJjhiA9TSLqJ5nK628HJq+VbOvgdIPG1uchInQdgmWABELqBCc8cw8D7cxqfxSHwhTiVoncDspP9cACELILZcxHNRGaeZ8i6mDx5Km2mD0qjaXAPO5RNb/y1FjUxcv+018U549y+19S9T4FRt3d4G0K+maCL0T5Y1Lso86CzyEesa312CHsN0QWCzaTwEXK7sX+mcNzIJXU82gabsAwiFyGDrq2Zfu0mhewIfyEEBzuXH/LWM1m06zzoD
#qvZAsWtUJAtkg51t/iQ39jQMgjfrFYqZUf0A1YuWc0Ddcxq5SdKuZsHbCSiRrQQF7y/dTbxuPM9bd5ZdRJMwh18sFvNsy7uvtrx7+qTysj5ng4zExy+BSGRNcdZ21W3c0K18ebsMsuuT1tdak6sdTtHiKpJNAnbi+0pqt8yBK4e+fkNffPXMv5r9VXqNsH+9zgKv4flF5IVr/OcymKVuDSIEK5gNcTKDZTXxyCWI+xaOoHYMKjYCpI5WeIQEiUtQaWDf50FaQy27DRJ4QxNlIewajTQco83B8ODgC3GylN4HEcyFt05Bd8nFdfwIhtNShqGQ0UOQxtEKHweZCEGpB+YrZhuR
#SWge5BuRxMBqApmNBR6bWK2zXIDEk2JOKxAzYMpA2CJfSpjM9cFARePbBb1ceDQ1iF3g5XM3CDMRRCJbe0vhRubcYwHcI4tDKcDkW8Z+phpl4ka6PvACAccgZmRf+TgT/AUvH2EL4wPY2QDwD9aLTEWxofFUkj0IfCuXY+2iQL1COJEUPVRt9NPeUPxIgHwLG5bOWZrC0nvAMo6PT+UM1V2EzZrYj8hjka4jEUcCOEEq2JQdVWCql4K9UomM1GsDao/mxR04UZwL5YzR6ynXdLXOk3UueoBsWQaQg9PFlciPQT4ej3tFawSX8yqGI/pJQB/nzVrJy0/0/zNoL44PPiFaVPbn
#ywQ0mAy3pcx0c0dfjY+FRz6nTAwA+gI0j49iFfvrUPYz8VLmDj65BhMCwCmOYHT2N5iPR3DmPrUFPRI2wx4e7cUZwqniOmKBcECCQlQx1vB7MUges+VwJB7p+BndjIUoBANSWIreVaJkDJ4BjpixkwyOAZ7liMgg1nLUe3pi8OTjH54cPzv+6tm/D8ewf8BAgDU1AvxIfZgHN43HDtolWCdrmdFmMjqtcKOmRtSgbcNLwFjQzmCt0ESAcQc7SCWuAPgEIjdynLGYSgkLzNZSfPG733+lUPl6+j3QLqz9FhFufD098wPaiiP/JvonALF+FWHpvKv4msq/rQPAlZbTBKqFHQaE
#17CtCBe1RneK2e6wYSnqzyEfhjgSuBwheYHDcU845/CA7ciTGPgjIIJfWyqcGkPKDRmOREREKzhcggiBpAOQhW3z8WaMIMgH8DzdBwA5EaSFJiORxeVxuRE2BnaVAPJK+AU4oIcnhjjUdbnXoCMBg0ulg2MSXoBNHyQ5I1sDiIMINgQoPEjwWYbPxsAWGgH0Z3gZP9Kk0iDPgmurqYyTAs5XYbMHh0E2wQfiGzF4N1U8ZnwNCpwXJG44VissHtyL/2TB0d72AqzsHN7cP38OJHvCkmMwPBiOL0AjuQFWvW2mF+sgzLkZDDAxF0si6cLcFp5Q29bgwQcB0iVFSMCpbsSjC6IK
#KM1FqAEKH5TMU0FhJ3GQCJsxhsCEleW14UTBp0sWrbgpsFZ6eegt48CTcAYlE+4pJ3Ztmm/FYHMUDXvGuKq7A4YYiL7+X979eXN/2DdFAfHsZ0+dzJ0DzWWei7qsmCOU0sUa5SjxoMTN6F/Qsx/QlBIJXwkU48zXkUcM5ZzMPudMNZyki0Gh93/vhmtpzk57pFlhyG8ENxBOyvaB6A/ev//tsNcfif7h8eHx+16/taf+tdL3y+Gh7lvtmcp8nUai3+uLL8u+X+KDop06Ap6o3E0Gs3036Dlv4us0nsO59Uai5xSqwjUK4Q0+e7FBoNHbc242qMNGADsE0bUCjoW3IMNhOSmc
#gXTh1AaHdOnyxl0RX4IOLxCNrvGhRI1sjHZNDarUieH5TUOnd+Wo9weVnoQ4Rm8HyOndlLjp+LUbgdQl7QrtYrbvx1NSFYux7+21NIwKFI9qh6WXVA/XhPmX3wAYyyX3al0+HbT/JUPgtPVZvgDlU9YwWhBxkVLpAgcAng4ngTYGCQEXJYiLxjKQBPDpR7weA24D2kW0gKbAAeYI6F37Fw7KKONkHZivz/c9iLLqVgx/NY1l+29tPPdboVhFg+0aLc44Bs58F8HRxOGDxIu/B9D/U3xznsar6yn+Zm5k2HAStUd7nmWteSPhtK3hUxMFE/hfby6iB+X3Ht9FM3JMay43PoE/
#c+EscvHEhmZJiuuiF9Hi1hGbzqTT1nrGNL0Om8vTTY2nquHUzS2cPeGLo/8udQjh6AWj289aoAO62UzcrKMJ/H4N7Ox2ma4FWzMT5vfTPE4O6svzSOJUV1Uxhc5B10K7K2aCq5oOtmh7Lg5/qOKJsjoaoAESzYV3KMLyBvpWuhzaX0DlpB15aMGBWofUizybFPo681ewG+PwcGq4gkF5OrSgWlt8egLDHxiLNA2mUzkPwHRkxcWBzjIUD24aoBaaid8Qk8kODvn9c6Upw2n2nj55+rvx8dPx0z846dPewaFHrAOpE97+EZRdh34Hxj+lvjcxaDOawdDESRhvyEY3bObSRp6e
#nLwWOWpKGaj9MoLdiJW7IcXK50VfXp1MLifX16eT2wmbGVrQP39+kaGVeJW+XcKRTxPgV4NDmOe52WeoCURvD1nZqZu7aheVtQO4DDbe0sPYtz2Z6JsI1ofh9BjAarN6/6YJkCtnfey4lCu3oVMV2FNu1tczdehAzfoHxdq0Nx4ViHpv48z72HL81yyOiumeq7gDffm1ewyrgzXcuXRBaZIdxtEtrQEqkQ7NozRD3c3wSsFvWdddAJrEXKaEo3sMa/SyRtQ+nIYDM7dZNKuBXL9pXUl1hr6MnLtpfZS4gZ5tpK2g9TiMF+UwN3KB+ulOtNPtKj2NWJeu1KFal8NMgJXuxnpu
#1TdxfgpslKQLk5A9d0l9fbMx24njj+4qLEfDO0HlqN81VtnUHgM4ORzWi/jj7jGKptYYExDoeceFGG3tUZIk3JwsAXtk1nWwWhdrTHJH+9N8AyiwczSzsTXOi/UMhNarIMp3jlI2tca4WKE76+wj/p9l1c6x6l0ad6n8goyjHUHX0Mca9TJ2KbThVOborWO0riH8oEY5agLkVhdXoLyrXaBrUw2F2vYfgSuNk+y4nO8WVgRtLhBPF5I0tn3nLGPFcF4c0LFGrE7JK9MMC1f8s3dpDsaTgUKCVx+BF6AfTelgeAUOyk5S2KyFclJRQN0QFDoJ1tQ6abaP2TFJjh7t6ZsrCVXs
#Eu2hNA6pE1v4201esNrJdw2qzgkts5xuiH6Et6BgXszRXCOcTFeWUadBgL+z84d+4whJ/BVZKz2qRy/qx1UuTaZhGWxo/Ymxh+pRRQwXKySr8+TyAv+xwwnpfKbNKiqq2S/vLgRF1oECWUD05TpgkkFNLsIrgwLWLsjc8AbVyixn780cDlFWuRxo0Au8mDhxw3AGO6wNQ62m69k0l8m2RmoraG/gkUOTJw2vQbUuosLuotITXCzugG61yQVH6BplMJr2ifuFw9ZjZw4r7oRvCfs5yKc8uX2lDBP097LtPYbVEKo9e6poqkfaK+Mfysj3U/W+x858fEtDoYuSXXu9wbfBcPCX
#n74eHg7epXIhPwJmnpFfa1AZfjgcfPvN1z8dDosLqnK4LTN/bb34ukeOM9XTcI2+dVNyuvZ0T+UnAaqlaEp0LgJrY1CYN4UapUZ4hbCE5jMpgbh9H4BbA1lPWU9BloRglEymJxcXAq3I0F1HAA7Qg2IEOCD0gemy7W35yzbV4acnnDfxG/kYgrnztag3/kuDY/dFuJY/c9wj8f4XGfgI/vtFRj6iJr/E0EfiG/z5Rcb+qWXMLV0cx6Ex7W5k5rb2a5vo1138QFyJYdPiMUDxZONG/+Tr/2cCvmrzC4x9VIz9j0f5o3LhvwxBNR4PotfLFLh0W8d+v998QbYn+uycCNf/2/bb
#0p/FWwet4/4D991IvjtmwT03bxvh9Q/Zetup79r/vqc+FK0ItmOqjqe+RSGwI3dY0QB1BkNlWnjSVrD+ScqElZpHVpPjREZbsHqrHgO6EBgX+v475sCePG7wDgmXTCGRJdIDhVeypnpwCO8M31mzJ4q1T/WHVh+rlw9fCE6mojn43ozCIsqQLr6HoLB3Xu0ieJB4YS8kXQw8LkHtQ6c8CCRQb8cCDtS5wFAODoihq+nImFB+BCsI9UqK8hPwOkMnhUgxJ4VCQeIIjEqOlAGVXKCzi6MsCBB4+xbh/x5VkI5DyU3jyt0RBQMMyFomEDloUKVuyOau9tTRu9tNIjH0DMz4SKZD
#+xao2A79nxqfBhhAEgMgHWs8+6LFjsDCn/LOxTpEwx7XAzZ4C8sh7CsbS6G/K2LV8Bihrz7f/mFp2MLjBbZG3LN9lX0dwvIcw4B+GJ999CSlM42V12zYU6v5dFDDkirAzY2i+wLNf6eIzNQ3cq9gLlgfn6cJutYojgd1wWJduBCBYfKCeAmUmQi+5BcxNE8DH7AXzOrxzM37mVAXP07mAT0LjgEYiRUQMZCaEc2TxWtcFDleYXDE9gTsooTuvgpfhR/nDrf0x7j8LMBYQ3YujHRg2GsY3InnDvRy3soZozsZWTwtDI9elhH+f3XMJAG/+sc8uwrSUpcPXwswczHaDNbIt9++
#is5FO0y1z+O1t4QloVugjDb7/dMnYyNyhldZetkLe3ORxFa4xFTmGGaEcXzWG+FMCZCvXWS2kh8OKdyyfxfxRZTfF06cFmi7bRj0qrSMYUTNNC7QpONDBiyD7JyAgi4jikNcBqHP9F3BWNMj5txgkBMQEQWGiJ+ql6TILh2OSxY/CqKTXEaElhQkQB6zEf270r/4x33xaetAtZtoXGzDOn8YYxQrhyRMc+DlK1AfqnxIBSieqLBFa9r2fajhKOLwP+JIjjkeDIRQ2rfjN4bW1X0N4Nuu603yvosowhd50mHrMEOTMhHJB9mwEgJLh77moQgWfODVu/kGrPhJqPn5pLfDkd9+
#r/wg4svKfA0xOpX32+BRwqRg5uXtuxoFodMwYCNkqnDpFGtTidRUQ2GsNfA4NSusRoWwzgEBN62TfCpkhBnQiJLcpzRFVM78eAXC1/lrjJRN/O4RNk6NKO5vUGHjeK2tWbnw+KZkeFDqNYeeii1mlxacPBF6sLoAcYa+TA6h++Gk2mzrYZfMBt2VxIvsaThCqPpwfA1i8Wp+SvurR3QXx8tR9cwzawAZi53bh4fwx2xTUXvHpXhWqoKgQ3iNkcmkVAF9+yC9UAMU7wju9xRSDyzRc1MfncOc8swxINpZqyKUjUtBHbD47v279/f3/TJQoNp9Rzw9yUBXqymk8b1D/fAeXYMY
#/YGq71ioUFySpQHHgVYCv2gjiA7uAoA4FipwVb19Xr3PRM9kPdAW/ZkuhWsrdzHLfSSWUrs01MsdV/hDRo6GDnbAQHtL83Z4y3jFFe7WOa0L261tGy8w23vUryfb29pXkNt233Id2N7Fjn9ob9kQBTAcfgYOg2LiWygzEgljq+T7B0QqhWPMUo0bB3KSE22ZUzblpVQafFb2CLKAD6C0NuWPMIv7pggiVWk598+fq0QcJUfr6SRk8swkht8BRyIhjhNpJgWLdNFqcdEY8WPJYd9LVF/Z/MTIOo71gr8zHWaFUV9g/eYHZVifHgT4wndc3OS7H4VlC9vn/7Uow7H6T8dPtA5T
#72kTZVPPYbM9fUjRpGVz1jExeBOFvYpJ4cWPlW7pPoLoibwYs8fE3e35H0ALgR6YTomXyg7eKg/Hasgt5p89NfNqbk//YEIO4abAUNLSwjc0BrqbJXmQiQcM1SzvcPN0LYmzviMZ4Qpi+aVcrMzuBBkerY4vQ33fWh9LUAWJIqPERloVe3g4mCZhkDfC71K686FOIUDpC6bkrHQYwAttJMbzqldowGgFpFqYkYPakkYcHwzWsbn8/rAQQ9rcsgIiUfSMUHitqZQGJ4p5a+Biq+Dvijsg9SHiR/JRIb9Bhdso+nOoeh/KrmpwRuimUuMwjELfyQMNzmMW3binWvgZKt4/fjLV
#M32Zj5FIWjmrUkhbBBsRS506aNiSOZQLq8411uOZoNwZBlkkQ6ih9CgXfs1VZCl1kxJE5WWqK4r+uMBK6B1rvpgmNgPe9yFIElD+qifomfpo9ZhsqL2rr/iersf5L1s3rAkZw+YIm8+7unjKrfgnEkaFTgeECTiGh4D+LMyL9sVv8AXlvo1UgqoySjQrgNZAxkjiuXg4Hv+bgcC4PZXCuOITw0ic7fZDxRuhDoojeC6KNcHZIJM1tmMZZ1s6cszDziMtfYI+xr6syNxohNBIb0sHSMwJG8rA7p2LoUO4Qt8WGXPsVUYQeyrNV0VwY9g480RyJWMLDFDBA5jF7BZHVzumHksM
#EMB0MHYrexyqwzmelGBs+rOa11dVpwpaLSGAfUs8gVlgDcjB/RFLEzS/Eq6oVGX5RBLk4sMRPWBQLuakgC5Bih1A41f/gQP4lX8+Y8rzuzcntxdXb8TF6+urm9vprzDlz/354v/iLDnTuciZ1Ql82cEYFCTTpD1SruGjMlrqiIweKlMSrFd3kULwqcpBTrLjXqdh0Ff/QTpWNbnu/ZFtXqfByk03GMTod++pcsnZcJUUxLl3Z12VYu+O+21SdVLVcPYDjsWt9ttmW3AoXYcg5+yAM9DsCBNm8IxBupKA3rEC7IIFKhwlm1XkbddOYVBLGOjeVZnuVCuqAMQV3VJ95jD7dy4n
#3qMTlsjpPhVLq2tJxT6VO6ZzN5iNb9YKXCh08w4Iodseqdo6O6YtmpOGxJ6320fpfuCUxY6d1S8Oa1O7tlp0U+ypG4DsXipY0qhH0XUA9ko5Or5XPS98bJ85DJYaypZxfuImpMV/5ij7gF13cniQ790w8N19tqCgV8zOMb/7LaE6Aq+ka2/gIE5zMciuIxQlRx30L2LRCarE1bm/iit2mLbdsLCRuiIjh9wXuKRC7ruBjhKNHbqLR/6yJwFYhXlLboGuioujq07cgnIH9C7QOO+yg0onO9tgd0eMkHdu4z07dJQ21cXt1wl5oCIikuWlQO44Hcp/dHPsDcTmxJR9ulO6f251
#B2xA26wDIkAz2j5zVZDuma6ruWMh2PEucMxsv90dylQwBwulhqoqbYeeJI/1qZ4G5Pvr0ItVNZgPjNIVlqKmoI8uS53kuestnekymOdUwO+FXLoPQZx26YvstFjtbXwXqDyYLhPTTo18t449WvO1OvanNcO579SOzB52jmDHnk0JYLu7apHD3RgHFG9Egu0M28rsnVHJQF3+h4tJ7tfTBNl+PUk3o1o9hYLYtesbQNtFVzoz+pWp7J2xtsz07IpD6DrqTs7YhS8jCz73SoYJXinvZnXcEiwx33eKtLIds+o+ylY8R4+ZVZZlF96VQ1DtD4dipbjEDTrLO/bGXs4rMIrVg47d
#yNQ0Zjz72IFSKp0r1c/V5ws69n8pI6zsRpXlsg4ytewHZm0agBUVbqr6JefNfcYw3BEBgSFYewxAdFdajtP1Cp0iewzARdw1n8Kyxl3Br1VUIvr9jl2pBywHbmNOv9zn1LknOgoA+lhDex+QFbA+j9PORnd9BIWyex4YIAzqSEVRwb22/dloQhn7Otx4nxkNTnAjfRpB7nK32RPvsdbCcsQJ98MpVmr0AArMHfuqZF3nLsJ6aDZOHGDFKIxxoizG3Yy8aKwtotP47IFqDW1fTa3fmzh6oaIY1Ur+3/vf+jM9ubm4vhXT28nN7a805c/7+b/x/pPthfdxKppNJzDPkIvra8uD
#Q3hchoDomGFgBkAu+YbrivVf/eny9fP306vz27eTm7P3rwMvjbN4nr/XY765fa9cdzreQQfRkcyoRXLqyEVVYDUTLNyFku7q5gxjpTK+UK7cPuII2z+JImLypugbQxylLPbRoEfQNWSrlqG94aCBrrMRXi6qMrErNo4yDrl3k0RkWqkWLn0rgVIpzqJFGGTLcXNFGwX2yrNKpRpo0ODpEMVfWH6qKDFT9CwqHdTrJdDNkOD6z7oWAxZdYH3yOV/HIvS5BC1VKuMaCyvpRpnoUfFNnd7fG5VpNhgLqu9keR1UTg8zqTCcKwfwzOuVSLfptKK6n3J/d4B5ZTWHH3W6eOXrABQZ
#W3wdYCToBaITv8KPBfjchQDQ/OEADrAzFzFWyT8ZRhP07Un7w5YrY6dpeWVlwbLYsBnVESwiMBH9MWY2CKeyMqILfmDuTMVC6DgIa+kM66ZV8/07VgPHRBUqzSBmbqoSssqLxFGRwMJx5ZWyW5nKTSuv1bfBrofV5+JM9ozoSV0WoqQGDKKzwyP61XJhZvS5GhMrABMSSwph8PeNNOl1jUDRETafGYWybdfmbrEALnEBHRIBarEOnaQnyF8zjmqgI1IpdhShl0nulpNayTHyFPQMz+BoHX1HTElNjPGseDcHLVIDo/gIh+tZ1UiKh5V6JHYIVL5MgQp7GKqhdP2yHoxOEdQs
#HKANq1/qUG/H/Chb5S+aHmZ3ap9fQ3rT0aWUnIBx8GNVeLxYgaosyDHixXKM4y2DqBoNHD0QB6epQR1TIgpT7jpnKq5QP+gfY8yo5hxFwggfunqa7Uzs07GQRmFF+6IWp+b6hdV4vYnvYxFABCbGEGTGmRB/Lz84x+XqdaUXnWGJQSyq9D9W/Qd6mVPx+RJzA4Ib1mUPYOkqgpQGRPEQYQQvVQsSXOGY43SqgTpNDAVHAG6iciu2NCx30KuVKVTtAQgDKruHOVgKtTSbvFaigilP4ROVip0RRYUB6y1FRgqXjCk6rfRLNS6yXIqG3CFtemhm9TrsT1Ua6g2bwsGZ3O70uhzV
#2KzE1EZ6zRTEGLYVuzjeW00UsFTBONY1fRsG8CBW6sZC8SpVCp+1Cc6WVHm+eHK+yhMus4NxoJ3gK8CyG4J2kaTmPu/q7e75YxG6dG/zhyII1RHItCesK25uC8BAcMGITw0zlGdFpStTIGuuDkDtHw52L2/Yb2ODmKbp2B0QU4u9dDxnxC9td3Ah9oxX7XmUxUYh++k6ygxNcUT4VkopgAV21SyikGX8GRGMnSvZyc8gm+YDlH8TPcWvVdcWKtJQNCVrwynQIAT5HQdoTPr5x0QCLK7DsuvxUVSs0t8BsphqZSGi+c2P4yd7k50p/ID5PX365MmTRhBXAiYrC2j6REe5oq47
#vSIRT/WBAUCZ+C2nKtAxUs2ACjkaCSX4d2GlIHSKgm614mpDIwzYwovqMPdlWtxvv73vt2Y33GqhQiusY5s16rBPu3CsNWsO7/FBwdah0bfb+Ps+GoQqn6ZzczSKKzGXMdseIUz0V4MpdxvXUMNsQ/lAK41LlvtWgPVewhB/at5S4ayVD1P0lFjuNX8Rpxu36TqZNRL6XwqG9VnT1yVXJZrctV4XxeOb1lEfy6jM0S/K04ujKusicY05akEklVmh8oOYzQMZMU0hCgMSCT+O+viYrqZYQyJK1HpRxfRo3gEqh5TfVS5rVF1VLQFj67E0z9JQoEOP1HLf0F7TY2vovdbbdzMx
#Zb00llHmvCHOXSCa448QoV28SvINq9UNSZlNpZx1QuS76Zb0F8p08FR6zvbhSqtfeYC4XMHuhaiKH0WFddKgQeCRkw4Bg/zOL26NnUIIlgouZwdgbAp92AVxEpMGtFa5jtw8p89zCv58D7Ax0tTIXYaIWfqVlCdtfHDInq6LCNcB9IT/kBHcQTHZ0cwQoDtaNqmt0EV/gkYJYNv9M+SPeynrjRNMsbiONtcIKhvbIka4RFoNw7ASA8Cj0vZhvR5TpPFjAOQhNQ2nAxRMHD2EUPs8vwI/ZVP74JAnUWGdMCjbjeU0BIRG9xR+agUI1i5uoRpVq8jiAEp6ZuLwBypq8UWBV0W+
#aiTp83NkC5f5J+wzxiT1tvSWnakpxjYqpzuoICICRo1iQsUyDHWhKftJq7ursPU5E6bwfnXxfJWZPnQZIKM1eqgoR5SMHNDy1Tfd0H3uFqVDjRxNVs60FaDKhjKdUlAif/FPKbEHh/QNP53iSrcRCASt45Yf35u5/HGIQsswbWJMziRjJtIeThOliC4rEDa1k11YbUqm9iBzK9VLj9zqYWuqbLWDJzemKBYR4ShPMSWVLmz6DS1reWOU494umnbpmzslYClRa/CzZ22CXtXNWYHZ1jzaLhBhXrDkZh5WFy7sXfzaOaI58HSpNORH5dcrsZp9ZNWE3KoPEDgVfqgE4wMLXlW9
#dUC21LD8ambAZ+zvkwVM2ztscCAbgHT5xOxKfW6PLTkWDMBqciy7R+BBpQW/MMkfAzU+GppqA3CpipGhz21TBZWi+YbzFA1JFbUKNA07w5/6t3h4T7q8eXkvBzbPB4n2ivSkTy59rMIiMqQ7AQIiMe4AtTNefdTQA7LHEP7aPBdRkAcYriqrF4bGrIf6t1pnzZqtELlKu1qn5v3iDxZvMCq41dp8qj0xqsrYr5CiKw+rvZu+NkRb+tx7UnugWn0dKRapmywDz8UvMwL/n+NH5zz1OTAlZXYUuqtPoC+neqghqIrleLmNgde1wW5jVrQHw4bxrM8KbuORTfCu51+1rNhUDNre
#tisJXKKbxHqtuACdXwdtod5JUXYDFbegkOZW9A9fb5Qy35DwhfgnvUR/1kndlA9o3uq3FbXxwXoLfeNaX5xkRVCAdvPF1hr7x304ucqSd4h+YxdqJ+a9rP6OLLqWi52wBq7DEsq5n/YtcqpnpzVPSbUcQkxzp4sBtalSavUahX1PVMz4/rO26RuFtnmGDRe/prAi+bjmAI1+WSCn/f6ebniGpi69pXF5bdR+za+vxdTVfVk3JVA25FJdcc3nZAlZl5rFDLoIPpcqVKWAVDrrUZN+uqaCEWXGPKeRFIFsMNSAruTIjQ6S30dHXOX7ucLDizgqZzAvr/XMWmkqYG0Shlp3+Ie4
#MM70Z9qACz4B0tYf3wXoHdOfmu3SZ7TTmuQfiafQLI7o2neF+9E6JZchGIlnOAx9mCLkz2pr87SCINanK1qOeGqbDeiXbBx8LCYRXVkBBlGWv6np0ieJ+a5wvBNQz1QMgA1/wiZ9eYTTGgihvoIHTfwaxNDTMSqK9eiyJ9phG5QfgdYFLgp7VrncDw69wr7+rqMZ/QMX5ST6qV7G7LSs1eduOVFT1UKUfxPWtYGO0rgtA5AKVCos1nqlqd3gL1xt/DFDnfNWfFR0HYX4j/4ksXFdAghJnm2Pv8hJNX5gM8QJXIv8CI+ovrLfMYKmu2NIO6WVi0AfHh0I13Q2U1lL9tac7Ifg
#sANm9vt7ah3Pv+oCSVxexZ2hLJsrx5PkkpW9wt3phgpXS9Ywo2IsXPNafweIrhs5umuuvg9ToXcVDl98O4bKa1ZA2fCBmUoNzi0485SAZL0/+F9QSwECFAMUAAAACAAAAJxdOC4Pk5fJAQCHyQEAFgAAAAAAAAAAAAAApAEAAAAAQXNzZXRzL0ltYWdlcy9tZW51LnBuZ1BLAQIUAxQAAAAIAAAAnF1tL7YExAAAAEkBAAAiAAAAAAAAAAAAAACkAcvJAQBBc3NldHMvU3RhcnQvV2hhdCBpcyB0aGlzIGZpbGUudHh0UEsBAhQDFAAAAAgAAACcXcezFpjRAwAAzAMAABcA
#AAAAAAAAAAAAAKQBz8oBAEFzc2V0cy9TdGFydC9zdGFydDIuYmluUEsBAhQDFAAAAAgAAACcXdbTgHUfCgAAPXQAABAAAAAAAAAAAAAAAKQB1c4BAENvbmZpZy9BcHBzLmpzb25QSwECFAMUAAAACAAAAJxdDv2iVfwAAABaBQAAGwAAAAAAAAAAAAAApAEi2QEAQ29uZmlnL0RlZmF1bHRTZXR0aW5ncy5qc29uUEsBAhQDFAAAAAgAAACcXdagHvHVDwAATZEAABQAAAAAAAAAAAAAAKQBV9oBAENvbmZpZy9GZWF0dXJlcy5qc29uUEsBAhQDFAAAAAgAAACcXfWn47HD
#HAAAKWkAACAAAAAAAAAAAAAAAKQBXuoBAENvbmZpZy9MYW5ndWFnZXMvZGUtREUvQXBwcy5qc29uUEsBAhQDFAAAAAgAAACcXRzs3cUKAQAAvwIAACYAAAAAAAAAAAAAAKQBXwcCAENvbmZpZy9MYW5ndWFnZXMvZGUtREUvQ2F0ZWdvcmllcy5qc29uUEsBAhQDFAAAAAgAAACcXQKW4jICHgAA/ncAACIAAAAAAAAAAAAAAKQBrQgCAENvbmZpZy9MYW5ndWFnZXMvZGUtREUvQ2hyb21lLmpzb25QSwECFAMUAAAACAAAAJxdlF6KR84oAABK9QAAJAAAAAAAAAAAAAAA
#pAHvJgIAQ29uZmlnL0xhbmd1YWdlcy9kZS1ERS9GZWF0dXJlcy5qc29uUEsBAhQDFAAAAAgAAACcXaP/gJH7GQAATmMAACAAAAAAAAAAAAAAAKQB/08CAENvbmZpZy9MYW5ndWFnZXMvZW4tVVMvQXBwcy5qc29uUEsBAhQDFAAAAAgAAACcXXeqhMrkAAAAsgIAACYAAAAAAAAAAAAAAKQBOGoCAENvbmZpZy9MYW5ndWFnZXMvZW4tVVMvQ2F0ZWdvcmllcy5qc29uUEsBAhQDFAAAAAgAAACcXVDTXh0SGgAAj2QAACIAAAAAAAAAAAAAAKQBYGsCAENvbmZpZy9MYW5n
#dWFnZXMvZW4tVVMvQ2hyb21lLmpzb25QSwECFAMUAAAACAAAAJxdqcXRPFIjAAAszQAAJAAAAAAAAAAAAAAApAGyhQIAQ29uZmlnL0xhbmd1YWdlcy9lbi1VUy9GZWF0dXJlcy5qc29uUEsBAhQDFAAAAAgAAACcXYsO302EAgAARQQAAAcAAAAAAAAAAAAAAKQBRqkCAExJQ0VOU0VQSwECFAMUAAAACAAAAJxdrLoYlFcCAABQEQAAKgAAAAAAAAAAAAAApAHvqwIAUmVnZmlsZXMvQWRkX0FsbF9Gb2xkZXJzX1VuZGVyX1RoaXNfUEMucmVnUEsBAhQDFAAAAAgAAACc
#XZiIko26AAAANAEAAB8AAAAAAAAAAAAAAKQBjq4CAFJlZ2ZpbGVzL0FsaWduX1Rhc2tiYXJfTGVmdC5yZWdQSwECFAMUAAAACAAAAJxdJHsBYMQAAABGAQAAJQAAAAAAAAAAAAAApAGFrwIAUmVnZmlsZXMvQ29tYmluZV9NTVRhc2tiYXJfQWx3YXlzLnJlZ1BLAQIUAxQAAAAIAAAAnF2Jv2+BxQAAAEYBAAAkAAAAAAAAAAAAAACkAYywAgBSZWdmaWxlcy9Db21iaW5lX01NVGFza2Jhcl9OZXZlci5yZWdQSwECFAMUAAAACAAAAJxdUpoO/cUAAABGAQAAKAAAAAAA
#AAAAAAAApAGTsQIAUmVnZmlsZXMvQ29tYmluZV9NTVRhc2tiYXJfV2hlbl9GdWxsLnJlZ1BLAQIUAxQAAAAIAAAAnF0MHmUHwQAAAEIBAAAjAAAAAAAAAAAAAACkAZ6yAgBSZWdmaWxlcy9Db21iaW5lX1Rhc2tiYXJfQWx3YXlzLnJlZ1BLAQIUAxQAAAAIAAAAnF2h2gvmwgAAAEIBAAAiAAAAAAAAAAAAAACkAaCzAgBSZWdmaWxlcy9Db21iaW5lX1Rhc2tiYXJfTmV2ZXIucmVnUEsBAhQDFAAAAAgAAACcXXr/aprCAAAAQgEAACYAAAAAAAAAAAAAAKQBorQCAFJl
#Z2ZpbGVzL0NvbWJpbmVfVGFza2Jhcl9XaGVuX0Z1bGwucmVnUEsBAhQDFAAAAAgAAACcXSs/fkZoAQAAgAYAAB4AAAAAAAAAAAAAAKQBqLUCAFJlZ2ZpbGVzL0Rpc2FibGVfQUlfUmVjYWxsLnJlZ1BLAQIUAxQAAAAIAAAAnF1G+q7wtQAAABYBAAAqAAAAAAAAAAAAAACkAUy3AgBSZWdmaWxlcy9EaXNhYmxlX0FJX1NlcnZpY2VfQXV0b19TdGFydC5yZWdQSwECFAMUAAAACAAAAJxdo5l5Dq0AAAAWAQAAHwAAAAAAAAAAAAAApAFJuAIAUmVnZmlsZXMvRGlzYWJs
#ZV9BbmltYXRpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF0nXbS36gAAADwCAAAkAAAAAAAAAAAAAACkATO5AgBSZWdmaWxlcy9EaXNhYmxlX0JhY2tncm91bmRfQXBwcy5yZWdQSwECFAMUAAAACAAAAJxdRTXk7hgBAAC+AgAAKwAAAAAAAAAAAAAApAFfugIAUmVnZmlsZXMvRGlzYWJsZV9CaW5nX0NvcnRhbmFfSW5fU2VhcmNoLnJlZ1BLAQIUAxQAAAAIAAAAnF0nDvA4twAAADABAAAuAAAAAAAAAAAAAACkAcC7AgBSZWdmaWxlcy9EaXNhYmxlX0JpdGxvY2tlcl9B
#dXRvX0VuY3J5cHRpb24ucmVnUEsBAhQDFAAAAAgAAACcXQPtTw7ZAAAAjAIAACAAAAAAAAAAAAAAAKQBw7wCAFJlZ2ZpbGVzL0Rpc2FibGVfQnJhdmVfQmxvYXQucmVnUEsBAhQDFAAAAAgAAACcXe374onpAAAAVAIAACEAAAAAAAAAAAAAAKQB2r0CAFJlZ2ZpbGVzL0Rpc2FibGVfQ2hhdF9UYXNrYmFyLnJlZ1BLAQIUAxQAAAAIAAAAnF2EVRk1kQEAAEYGAAAnAAAAAAAAAAAAAACkAQK/AgBSZWdmaWxlcy9EaXNhYmxlX0Nocm9tZV9BSV9GZWF0dXJlcy5yZWdQ
#SwECFAMUAAAACAAAAJxdhpAtKOoBAABcBwAAHAAAAAAAAAAAAAAApAHYwAIAUmVnZmlsZXMvRGlzYWJsZV9Db3BpbG90LnJlZ1BLAQIUAxQAAAAIAAAAnF0Ah5qE/QAAAJYCAAAYAAAAAAAAAAAAAACkAfzCAgBSZWdmaWxlcy9EaXNhYmxlX0RWUi5yZWdQSwECFAMUAAAACAAAAJxdbHBCvgkBAADgAQAALwAAAAAAAAAAAAAApAEvxAIAUmVnZmlsZXMvRGlzYWJsZV9EZWZlbmRlcl9TYW1wbGVfU3VibWlzc2lvbi5yZWdQSwECFAMUAAAACAAAAJxdilkH1gABAADw
#AQAAKgAAAAAAAAAAAAAApAGFxQIAUmVnZmlsZXMvRGlzYWJsZV9EZWxpdmVyeV9PcHRpbWl6YXRpb24ucmVnUEsBAhQDFAAAAAgAAACcXcCeNBMpAQAAdAIAACYAAAAAAAAAAAAAAKQBzcYCAFJlZ2ZpbGVzL0Rpc2FibGVfRGVza3RvcF9TcG90bGlnaHQucmVnUEsBAhQDFAAAAAgAAACcXSjbu8zNAQAAGAUAAC0AAAAAAAAAAAAAAKQBOsgCAFJlZ2ZpbGVzL0Rpc2FibGVfRGV2aWNlX0F1dG9fQXBwX0Rvd25sb2FkLnJlZ1BLAQIUAxQAAAAIAAAAnF1qnXsmCgEA
#ABwDAAAjAAAAAAAAAAAAAACkAVLKAgBSZWdmaWxlcy9EaXNhYmxlX0RyaXZlcl9VcGRhdGVzLnJlZ1BLAQIUAxQAAAAIAAAAnF2Hzsg1hwEAAPQEAAAlAAAAAAAAAAAAAACkAZ3LAgBSZWdmaWxlcy9EaXNhYmxlX0VkZ2VfQUlfRmVhdHVyZXMucmVnUEsBAhQDFAAAAAgAAACcXV+gSZL/AQAAuAYAAC0AAAAAAAAAAAAAAKQBZ80CAFJlZ2ZpbGVzL0Rpc2FibGVfRWRnZV9BZHNfQW5kX1N1Z2dlc3Rpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF3/YadrxgAAAFwBAAAh
#AAAAAAAAAAAAAACkAbHPAgBSZWdmaWxlcy9EaXNhYmxlX0VkZ2VfU3RhcnR1cC5yZWdQSwECFAMUAAAACAAAAJxdFJtyG54AAAAsAQAALgAAAAAAAAAAAAAApAG20AIAUmVnZmlsZXMvRGlzYWJsZV9FbmhhbmNlX1BvaW50ZXJfUHJlY2lzaW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF2xNSh+wwAAAFABAAAoAAAAAAAAAAAAAACkAaDRAgBSZWdmaWxlcy9EaXNhYmxlX0V4cGxvcmVyX1ByZWxvYWRpbmcucmVnUEsBAhQDFAAAAAgAAACcXTWKhSG6AAAAOgEAACEAAAAA
#AAAAAAAAAKQBqdICAFJlZ2ZpbGVzL0Rpc2FibGVfRmFzdF9TdGFydHVwLnJlZ1BLAQIUAxQAAAAIAAAAnF2+Ka3tzAAAAHgBAAAjAAAAAAAAAAAAAACkAaLTAgBSZWdmaWxlcy9EaXNhYmxlX0ZpbmRfTXlfRGV2aWNlLnJlZ1BLAQIUAxQAAAAIAAAAnF3VFLa1cwEAALwEAAApAAAAAAAAAAAAAACkAa/UAgBSZWdmaWxlcy9EaXNhYmxlX0dhbWVfQmFyX0ludGVncmF0aW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF3seEj30AAAAMoDAAAwAAAAAAAAAAAAAACkAWnWAgBS
#ZWdmaWxlcy9EaXNhYmxlX0dpdmVfYWNjZXNzX3RvX2NvbnRleHRfbWVudS5yZWdQSwECFAMUAAAACAAAAJxdsN160LwAAACqAQAAOQAAAAAAAAAAAAAApAGH1wIAUmVnZmlsZXMvRGlzYWJsZV9JbmNsdWRlX2luX2xpYnJhcnlfZnJvbV9jb250ZXh0X21lbnUucmVnUEsBAhQDFAAAAAgAAACcXXBPApe2AAAAOAEAACYAAAAAAAAAAAAAAKQBmtgCAFJlZ2ZpbGVzL0Rpc2FibGVfTG9jYXRpb25fU2VydmljZXMucmVnUEsBAhQDFAAAAAgAAACcXS+ObN20AAAAKAEA
#ACAAAAAAAAAAAAAAAKQBlNkCAFJlZ2ZpbGVzL0Rpc2FibGVfTG9ja19TY3JlZW4ucmVnUEsBAhQDFAAAAAgAAACcXaw2NdohAQAAZgIAACQAAAAAAAAAAAAAAKQBhtoCAFJlZ2ZpbGVzL0Rpc2FibGVfTG9ja3NjcmVlbl9UaXBzLnJlZ1BLAQIUAxQAAAAIAAAAnF2+K8wa3gAAALABAAAuAAAAAAAAAAAAAACkAenbAgBSZWdmaWxlcy9EaXNhYmxlX01vZGVybl9TdGFuZGJ5X05ldHdvcmtpbmcucmVnUEsBAhQDFAAAAAgAAACcXQVjw1upAAAAEAEAACgAAAAAAAAA
#AAAAAKQBE90CAFJlZ2ZpbGVzL0Rpc2FibGVfTm90ZXBhZF9BSV9GZWF0dXJlcy5yZWdQSwECFAMUAAAACAAAAJxdK+tD4bcAAAAuAQAAIgAAAAAAAAAAAAAApAEC3gIAUmVnZmlsZXMvRGlzYWJsZV9Ob3RpZmljYXRpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF1Q0JB29gAAAIACAAAmAAAAAAAAAAAAAACkAfneAgBSZWdmaWxlcy9EaXNhYmxlX1BhaW50X0FJX0ZlYXR1cmVzLnJlZ1BLAQIUAxQAAAAIAAAAnF3xxk708QAAAMQBAAAoAAAAAAAAAAAAAACkATPgAgBS
#ZWdmaWxlcy9EaXNhYmxlX1Bob25lX0xpbmtfSW5fU3RhcnQucmVnUEsBAhQDFAAAAAgAAACcXQgvQr/pAAAAoAEAACUAAAAAAAAAAAAAAKQBauECAFJlZ2ZpbGVzL0Rpc2FibGVfU2V0dGluZ3NfMzY1X0Fkcy5yZWdQSwECFAMUAAAACAAAAJxdzdWJp8cAAABKAQAAIgAAAAAAAAAAAAAApAGW4gIAUmVnZmlsZXMvRGlzYWJsZV9TZXR0aW5nc19Ib21lLnJlZ1BLAQIUAxQAAAAIAAAAnF0CLUm+kQAAAN4AAAAsAAAAAAAAAAAAAACkAZ3jAgBSZWdmaWxlcy9EaXNh
#YmxlX1NoYXJlX2Zyb21fY29udGV4dF9tZW51LnJlZ1BLAQIUAxQAAAAIAAAAnF016g8K6QAAAPYBAAAzAAAAAAAAAAAAAACkAXjkAgBSZWdmaWxlcy9EaXNhYmxlX1Nob3dfTW9yZV9PcHRpb25zX0NvbnRleHRfTWVudS5yZWdQSwECFAMUAAAACAAAAJxdvbmavbkAAAA2AQAAIAAAAAAAAAAAAAAApAGy5QIAUmVnZmlsZXMvRGlzYWJsZV9TbmFwX0Fzc2lzdC5yZWdQSwECFAMUAAAACAAAAJxdV/UvPxoBAABGAgAAIQAAAAAAAAAAAAAApAGp5gIAUmVnZmlsZXMv
#RGlzYWJsZV9TbmFwX0xheW91dHMucmVnUEsBAhQDFAAAAAgAAACcXdHOsYDGAAAAUAEAACMAAAAAAAAAAAAAAKQBAugCAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnRfQWxsX0FwcHMucmVnUEsBAhQDFAAAAAgAAACcXbgj5t21AAAAMAEAACYAAAAAAAAAAAAAAKQBCekCAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnRfUmVjb21tZW5kZWQucmVnUEsBAhQDFAAAAAgAAACcXVcS+j3QAAAAUAEAACMAAAAAAAAAAAAAAKQBAuoCAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnRfV2Vi
#VmlldzIucmVnUEsBAhQDFAAAAAgAAACcXej0NqbqAAAAwAEAACIAAAAAAAAAAAAAAKQBE+sCAFJlZ2ZpbGVzL0Rpc2FibGVfU3RhcnR1cF9EZWxheS5yZWdQSwECFAMUAAAACAAAAJxdBxv4F50AAADwAAAAKQAAAAAAAAAAAAAApAE97AIAUmVnZmlsZXMvRGlzYWJsZV9TdGlja3lfS2V5c19TaG9ydGN1dC5yZWdQSwECFAMUAAAACAAAAJxdeZexi9IAAACAAQAAIgAAAAAAAAAAAAAApAEh7QIAUmVnZmlsZXMvRGlzYWJsZV9TdG9yYWdlX1NlbnNlLnJlZ1BLAQIU
#AxQAAAAIAAAAnF1cYhfi6wAAAMIBAAAtAAAAAAAAAAAAAACkATPuAgBSZWdmaWxlcy9EaXNhYmxlX1N0b3JlX1NlYXJjaF9TdWdnZXN0aW9ucy5yZWdQSwECFAMUAAAACAAAAJxdyCAQEOkEAADmFgAAHgAAAAAAAAAAAAAApAFp7wIAUmVnZmlsZXMvRGlzYWJsZV9UZWxlbWV0cnkucmVnUEsBAhQDFAAAAAgAAACcXaQnqmS8AAAASAEAACEAAAAAAAAAAAAAAKQBjvQCAFJlZ2ZpbGVzL0Rpc2FibGVfVHJhbnNwYXJlbmN5LnJlZ1BLAQIUAxQAAAAIAAAAnF0CJmP9
#/AAAAMQBAAAgAAAAAAAAAAAAAACkAYn1AgBSZWdmaWxlcy9EaXNhYmxlX1VwZGF0ZV9BU0FQLnJlZ1BLAQIUAxQAAAAIAAAAnF0QWC2YmgAAAO4AAAAkAAAAAAAAAAAAAACkAcP2AgBSZWdmaWxlcy9EaXNhYmxlX1dpbmRvd19TbmFwcGluZy5yZWdQSwECFAMUAAAACAAAAJxdducnp2YEAAB4GgAAKAAAAAAAAAAAAAAApAGf9wIAUmVnZmlsZXMvRGlzYWJsZV9XaW5kb3dzX1N1Z2dlc3Rpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF2z4O+jzgAAAJQBAAAdAAAAAAAA
#AAAAAACkAUv8AgBSZWdmaWxlcy9FbmFibGVfRGFya19Nb2RlLnJlZ1BLAQIUAxQAAAAIAAAAnF3CPmRxHgEAAFoCAAAlAAAAAAAAAAAAAACkAVT9AgBSZWdmaWxlcy9FbmFibGVfRGVza3RvcF9TcG90bGlnaHQucmVnUEsBAhQDFAAAAAgAAACcXciEfZ3TAAAAcAEAABwAAAAAAAAAAAAAAKQBtf4CAFJlZ2ZpbGVzL0VuYWJsZV9FbmRfVGFzay5yZWdQSwECFAMUAAAACAAAAJxdEtENqiwCAADUBQAAJQAAAAAAAAAAAAAApAHC/wIAUmVnZmlsZXMvRW5hYmxlX0xh
#c3RfQWN0aXZlX0NsaWNrLnJlZ1BLAQIUAxQAAAAIAAAAnF3wOQbe7gAAAI4CAAAjAAAAAAAAAAAAAACkATECAwBSZWdmaWxlcy9IaWRlXzNEX09iamVjdHNfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF2vVfxDKgEAAHQCAAAoAAAAAAAAAAAAAACkAWADAwBSZWdmaWxlcy9IaWRlX0Rlc2t0b3BfU3BvdGxpZ2h0X0ljb24ucmVnUEsBAhQDFAAAAAgAAACcXX/yDJS7AAAAOgEAAB8AAAAAAAAAAAAAAKQB0AQDAFJlZ2ZpbGVzL0hpZGVfRHJpdmVfTGV0dGVycy5y
#ZWdQSwECFAMUAAAACAAAAJxdQWcncBkCAAC6BQAAJwAAAAAAAAAAAAAApAHIBQMAUmVnZmlsZXMvSGlkZV9HYWxsZXJ5X2Zyb21fRXhwbG9yZXIucmVnUEsBAhQDFAAAAAgAAACcXQLQeywvAgAA3AUAACQAAAAAAAAAAAAAAKQBJggDAFJlZ2ZpbGVzL0hpZGVfSG9tZV9mcm9tX0V4cGxvcmVyLnJlZ1BLAQIUAxQAAAAIAAAAnF2/igqb6gAAAI4CAAAeAAAAAAAAAAAAAACkAZcKAwBSZWdmaWxlcy9IaWRlX011c2ljX0ZvbGRlci5yZWdQSwECFAMUAAAACAAAAJxd
#xkCp5BwCAADCBQAAIQAAAAAAAAAAAAAApAG9CwMAUmVnZmlsZXMvSGlkZV9PbmVkcml2ZV9Gb2xkZXIucmVnUEsBAhQDFAAAAAgAAACcXYNKtF2zAAAANAEAACAAAAAAAAAAAAAAAKQBGA4DAFJlZ2ZpbGVzL0hpZGVfU2VhcmNoX1Rhc2tiYXIucmVnUEsBAhQDFAAAAAgAAACcXcrZegnaAAAAiAEAACgAAAAAAAAAAAAAAKQBCQ8DAFJlZ2ZpbGVzL0hpZGVfU3RhcnRfVXNlcl9JbmZvcm1hdGlvbi5yZWdQSwECFAMUAAAACAAAAJxdGfXLzcoAAABSAQAAIQAAAAAA
#AAAAAAAApAEpEAMAUmVnZmlsZXMvSGlkZV9UYWJzX0luX0FsdF9UYWIucmVnUEsBAhQDFAAAAAgAAACcXamSRIXCAAAARgEAACIAAAAAAAAAAAAAAKQBMhEDAFJlZ2ZpbGVzL0hpZGVfVGFza3ZpZXdfVGFza2Jhci5yZWdQSwECFAMUAAAACAAAAJxd/H3ZtucAAACAAQAAUgAAAAAAAAAAAAAApAE0EgMAUmVnZmlsZXMvSGlkZV9kdXBsaWNhdGVfcmVtb3ZhYmxlX2RyaXZlc19mcm9tX25hdmlnYXRpb25fcGFuZV9vZl9GaWxlX0V4cGxvcmVyLnJlZ1BLAQIUAxQA
#AAAIAAAAnF0LdrrhuQAAADIBAAAuAAAAAAAAAAAAAACkAYsTAwBSZWdmaWxlcy9MYXVuY2hfRmlsZV9FeHBsb3Jlcl9Ub19Eb3dubG9hZHMucmVnUEsBAhQDFAAAAAgAAACcXX2XtXy5AAAAMgEAACkAAAAAAAAAAAAAAKQBkBQDAFJlZ2ZpbGVzL0xhdW5jaF9GaWxlX0V4cGxvcmVyX1RvX0hvbWUucmVnUEsBAhQDFAAAAAgAAACcXcvcd4S5AAAAMgEAAC0AAAAAAAAAAAAAAKQBkBUDAFJlZ2ZpbGVzL0xhdW5jaF9GaWxlX0V4cGxvcmVyX1RvX09uZURyaXZlLnJl
#Z1BLAQIUAxQAAAAIAAAAnF2mstQAuQAAADIBAAAsAAAAAAAAAAAAAACkAZQWAwBSZWdmaWxlcy9MYXVuY2hfRmlsZV9FeHBsb3Jlcl9Ub19UaGlzX1BDLnJlZ1BLAQIUAxQAAAAIAAAAnF1LOPK5wAAAADwBAAAhAAAAAAAAAAAAAACkAZcXAwBSZWdmaWxlcy9NTVRhc2tiYXJNb2RlX0FjdGl2ZS5yZWdQSwECFAMUAAAACAAAAJxd5vycWL8AAAA8AQAAHgAAAAAAAAAAAAAApAGWGAMAUmVnZmlsZXMvTU1UYXNrYmFyTW9kZV9BbGwucmVnUEsBAhQDFAAAAAgAAACc
#XZAdk8XAAAAAPAEAACYAAAAAAAAAAAAAAKQBkRkDAFJlZ2ZpbGVzL01NVGFza2Jhck1vZGVfTWFpbl9BY3RpdmUucmVnUEsBAhQDFAAAAAgAAACcXRBAncULAQAA/AEAACAAAAAAAAAAAAAAAKQBlRoDAFJlZ2ZpbGVzL1ByZXZlbnRfQXV0b19SZWJvb3QucmVnUEsBAhQDFAAAAAgAAACcXcLQqrHJAAAAUgEAACQAAAAAAAAAAAAAAKQB3hsDAFJlZ2ZpbGVzL1Nob3dfMjBfVGFic19Jbl9BbHRfVGFiLnJlZ1BLAQIUAxQAAAAIAAAAnF1vFMRQygAAAFIBAAAjAAAA
#AAAAAAAAAACkAekcAwBSZWdmaWxlcy9TaG93XzNfVGFic19Jbl9BbHRfVGFiLnJlZ1BLAQIUAxQAAAAIAAAAnF20MaUsygAAAFIBAAAjAAAAAAAAAAAAAACkAfQdAwBSZWdmaWxlcy9TaG93XzVfVGFic19Jbl9BbHRfVGFiLnJlZ1BLAQIUAxQAAAAIAAAAnF3Juc5suwAAADoBAAAlAAAAAAAAAAAAAACkAf8eAwBSZWdmaWxlcy9TaG93X0RyaXZlX0xldHRlcnNfRmlyc3QucmVnUEsBAhQDFAAAAAgAAACcXdI2YnW6AAAAOgEAACQAAAAAAAAAAAAAAKQB/R8DAFJl
#Z2ZpbGVzL1Nob3dfRHJpdmVfTGV0dGVyc19MYXN0LnJlZ1BLAQIUAxQAAAAIAAAAnF3Nf7haugAAADgBAAAxAAAAAAAAAAAAAACkAfkgAwBSZWdmaWxlcy9TaG93X0V4dGVuc2lvbnNfRm9yX0tub3duX0ZpbGVfVHlwZXMucmVnUEsBAhQDFAAAAAgAAACcXUWy1jK2AAAALgEAACAAAAAAAAAAAAAAAKQBAiIDAFJlZ2ZpbGVzL1Nob3dfSGlkZGVuX0ZvbGRlcnMucmVnUEsBAhQDFAAAAAgAAACcXaTXbei7AAAAOgEAAC0AAAAAAAAAAAAAAKQB9iIDAFJlZ2ZpbGVz
#L1Nob3dfTmV0d29ya19Ecml2ZV9MZXR0ZXJzX0ZpcnN0LnJlZ1BLAQIUAxQAAAAIAAAAnF0ujtq8sQAAADQBAAAcAAAAAAAAAAAAAACkAfwjAwBSZWdmaWxlcy9TaG93X1NlYXJjaF9Cb3gucmVnUEsBAhQDFAAAAAgAAACcXfWru8CxAAAANAEAAB0AAAAAAAAAAAAAAKQB5yQDAFJlZ2ZpbGVzL1Nob3dfU2VhcmNoX0ljb24ucmVnUEsBAhQDFAAAAAgAAACcXVhv1SGxAAAANAEAACcAAAAAAAAAAAAAAKQB0yUDAFJlZ2ZpbGVzL1Nob3dfU2VhcmNoX0ljb25fQW5k
#X0xhYmVsLnJlZ1BLAQIUAxQAAAAIAAAAnF3jLcqW3AAAAAACAAAjAAAAAAAAAAAAAACkAckmAwBSZWdmaWxlcy9TdGFydF9BbGxBcHBzX0NhdGVnb3J5LnJlZ1BLAQIUAxQAAAAIAAAAnF1DFtrv3gAAAAACAAAfAAAAAAAAAAAAAACkAeYnAwBSZWdmaWxlcy9TdGFydF9BbGxBcHBzX0dyaWQucmVnUEsBAhQDFAAAAAgAAACcXaNa6mTdAAAAAAIAAB8AAAAAAAAAAAAAAKQBASkDAFJlZ2ZpbGVzL1N0YXJ0X0FsbEFwcHNfTGlzdC5yZWdQSwECFAMUAAAACAAAAJxd
#rLoYlFcCAABQEQAAMgAAAAAAAAAAAAAApAEbKgMAUmVnZmlsZXMvU3lzcHJlcC9BZGRfQWxsX0ZvbGRlcnNfVW5kZXJfVGhpc19QQy5yZWdQSwECFAMUAAAACAAAAJxdZM7C3bIAAAA6AQAAJwAAAAAAAAAAAAAApAHCLAMAUmVnZmlsZXMvU3lzcHJlcC9BbGlnbl9UYXNrYmFyX0xlZnQucmVnUEsBAhQDFAAAAAgAAACcXTkHa5+9AAAASAEAAC0AAAAAAAAAAAAAAKQBuS0DAFJlZ2ZpbGVzL1N5c3ByZXAvQ29tYmluZV9NTVRhc2tiYXJfQWx3YXlzLnJlZ1BLAQIU
#AxQAAAAIAAAAnF2UwwV+vwAAAEgBAAAsAAAAAAAAAAAAAACkAcEuAwBSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfTU1UYXNrYmFyX05ldmVyLnJlZ1BLAQIUAxQAAAAIAAAAnF1P5mQCvwAAAEgBAAAwAAAAAAAAAAAAAACkAcovAwBSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfTU1UYXNrYmFyX1doZW5fRnVsbC5yZWdQSwECFAMUAAAACAAAAJxdQZZnIroAAABEAQAAKwAAAAAAAAAAAAAApAHXMAMAUmVnZmlsZXMvU3lzcHJlcC9Db21iaW5lX1Rhc2tiYXJfQWx3
#YXlzLnJlZ1BLAQIUAxQAAAAIAAAAnF3sUgnDvAAAAEQBAAAqAAAAAAAAAAAAAACkAdoxAwBSZWdmaWxlcy9TeXNwcmVwL0NvbWJpbmVfVGFza2Jhcl9OZXZlci5yZWdQSwECFAMUAAAACAAAAJxdN3dov7wAAABEAQAALgAAAAAAAAAAAAAApAHeMgMAUmVnZmlsZXMvU3lzcHJlcC9Db21iaW5lX1Rhc2tiYXJfV2hlbl9GdWxsLnJlZ1BLAQIUAxQAAAAIAAAAnF1ERjZEawEAAIYGAAAmAAAAAAAAAAAAAACkAeYzAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQUlf
#UmVjYWxsLnJlZ1BLAQIUAxQAAAAIAAAAnF1G+q7wtQAAABYBAAAyAAAAAAAAAAAAAACkAZU1AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQUlfU2VydmljZV9BdXRvX1N0YXJ0LnJlZ1BLAQIUAxQAAAAIAAAAnF0wxNgmLgEAAI4CAAAnAAAAAAAAAAAAAACkAZo2AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQW5pbWF0aW9ucy5yZWdQSwECFAMUAAAACAAAAJxdyMHC6OgAAABAAgAALAAAAAAAAAAAAAAApAENOAMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxl
#X0JhY2tncm91bmRfQXBwcy5yZWdQSwECFAMUAAAACAAAAJxdwK1XMB0BAADAAgAAMwAAAAAAAAAAAAAApAE/OQMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0JpbmdfQ29ydGFuYV9Jbl9TZWFyY2gucmVnUEsBAhQDFAAAAAgAAACcXScO8Di3AAAAMAEAADYAAAAAAAAAAAAAAKQBrToDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9CaXRsb2NrZXJfQXV0b19FbmNyeXB0aW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF0D7U8O2QAAAIwCAAAoAAAAAAAAAAAAAACkAbg7
#AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfQnJhdmVfQmxvYXQucmVnUEsBAhQDFAAAAAgAAACcXSlNoCXlAAAAWAIAACkAAAAAAAAAAAAAAKQB1zwDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9DaGF0X1Rhc2tiYXIucmVnUEsBAhQDFAAAAAgAAACcXYRVGTWRAQAARgYAAC8AAAAAAAAAAAAAAKQBAz4DAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9DaHJvbWVfQUlfRmVhdHVyZXMucmVnUEsBAhQDFAAAAAgAAACcXZP/Hb/yAQAAYgcAACQAAAAAAAAAAAAA
#AKQB4T8DAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9Db3BpbG90LnJlZ1BLAQIUAxQAAAAIAAAAnF378DFJBQEAAJoCAAAgAAAAAAAAAAAAAACkARVCAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRFZSLnJlZ1BLAQIUAxQAAAAIAAAAnF1scEK+CQEAAOABAAA3AAAAAAAAAAAAAACkAVhDAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRGVmZW5kZXJfU2FtcGxlX1N1Ym1pc3Npb24ucmVnUEsBAhQDFAAAAAgAAACcXYpZB9YAAQAA8AEAADIAAAAAAAAAAAAA
#AKQBtkQDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9EZWxpdmVyeV9PcHRpbWl6YXRpb24ucmVnUEsBAhQDFAAAAAgAAACcXRU4uycpAQAAeAIAAC4AAAAAAAAAAAAAAKQBBkYDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9EZXNrdG9wX1Nwb3RsaWdodC5yZWdQSwECFAMUAAAACAAAAJxdKNu7zM0BAAAYBQAANQAAAAAAAAAAAAAApAF7RwMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0RldmljZV9BdXRvX0FwcF9Eb3dubG9hZC5yZWdQSwECFAMUAAAACAAA
#AJxdap17JgoBAAAcAwAAKwAAAAAAAAAAAAAApAGbSQMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0RyaXZlcl9VcGRhdGVzLnJlZ1BLAQIUAxQAAAAIAAAAnF2Hzsg1hwEAAPQEAAAtAAAAAAAAAAAAAACkAe5KAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRWRnZV9BSV9GZWF0dXJlcy5yZWdQSwECFAMUAAAACAAAAJxdX6BJkv8BAAC4BgAANQAAAAAAAAAAAAAApAHATAMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0VkZ2VfQWRzX0FuZF9TdWdnZXN0aW9u
#cy5yZWdQSwECFAMUAAAACAAAAJxd/2Gna8YAAABcAQAAKQAAAAAAAAAAAAAApAESTwMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0VkZ2VfU3RhcnR1cC5yZWdQSwECFAMUAAAACAAAAJxdHbz36pgAAAAuAQAANgAAAAAAAAAAAAAApAEfUAMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0VuaGFuY2VfUG9pbnRlcl9QcmVjaXNpb24ucmVnUEsBAhQDFAAAAAgAAACcXWv58mm8AAAAUgEAADAAAAAAAAAAAAAAAKQBC1EDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJs
#ZV9FeHBsb3Jlcl9QcmVsb2FkaW5nLnJlZ1BLAQIUAxQAAAAIAAAAnF01ioUhugAAADoBAAApAAAAAAAAAAAAAACkARVSAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRmFzdF9TdGFydHVwLnJlZ1BLAQIUAxQAAAAIAAAAnF2+Ka3tzAAAAHgBAAArAAAAAAAAAAAAAACkARZTAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfRmluZF9NeV9EZXZpY2UucmVnUEsBAhQDFAAAAAgAAACcXR/bNhR2AQAAugQAADEAAAAAAAAAAAAAAKQBK1QDAFJlZ2ZpbGVzL1N5c3By
#ZXAvRGlzYWJsZV9HYW1lX0Jhcl9JbnRlZ3JhdGlvbi5yZWdQSwECFAMUAAAACAAAAJxd7HhI99AAAADKAwAAOAAAAAAAAAAAAAAApAHwVQMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0dpdmVfYWNjZXNzX3RvX2NvbnRleHRfbWVudS5yZWdQSwECFAMUAAAACAAAAJxdsN160LwAAACqAQAAQQAAAAAAAAAAAAAApAEWVwMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0luY2x1ZGVfaW5fbGlicmFyeV9mcm9tX2NvbnRleHRfbWVudS5yZWdQSwECFAMUAAAACAAA
#AJxdcE8Cl7YAAAA4AQAALgAAAAAAAAAAAAAApAExWAMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX0xvY2F0aW9uX1NlcnZpY2VzLnJlZ1BLAQIUAxQAAAAIAAAAnF0vjmzdtAAAACgBAAAoAAAAAAAAAAAAAACkATNZAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfTG9ja19TY3JlZW4ucmVnUEsBAhQDFAAAAAgAAACcXVB1KFEdAQAAaAIAACwAAAAAAAAAAAAAAKQBLVoDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9Mb2Nrc2NyZWVuX1RpcHMucmVnUEsBAhQD
#FAAAAAgAAACcXb4rzBreAAAAsAEAADYAAAAAAAAAAAAAAKQBlFsDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9Nb2Rlcm5fU3RhbmRieV9OZXR3b3JraW5nLnJlZ1BLAQIUAxQAAAAIAAAAnF0FY8NbqQAAABABAAAwAAAAAAAAAAAAAACkAcZcAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfTm90ZXBhZF9BSV9GZWF0dXJlcy5yZWdQSwECFAMUAAAACAAAAJxdjBSLla8AAAAwAQAAKgAAAAAAAAAAAAAApAG9XQMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX05v
#dGlmaWNhdGlvbnMucmVnUEsBAhQDFAAAAAgAAACcXVDQkHb2AAAAgAIAAC4AAAAAAAAAAAAAAKQBtF4DAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9QYWludF9BSV9GZWF0dXJlcy5yZWdQSwECFAMUAAAACAAAAJxd2QckXO0AAADGAQAAMAAAAAAAAAAAAAAApAH2XwMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1Bob25lX0xpbmtfSW5fU3RhcnQucmVnUEsBAhQDFAAAAAgAAACcXQgvQr/pAAAAoAEAAC0AAAAAAAAAAAAAAKQBMWEDAFJlZ2ZpbGVzL1N5c3By
#ZXAvRGlzYWJsZV9TZXR0aW5nc18zNjVfQWRzLnJlZ1BLAQIUAxQAAAAIAAAAnF3N1YmnxwAAAEoBAAAqAAAAAAAAAAAAAACkAWViAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU2V0dGluZ3NfSG9tZS5yZWdQSwECFAMUAAAACAAAAJxdAi1JvpEAAADeAAAANAAAAAAAAAAAAAAApAF0YwMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1NoYXJlX2Zyb21fY29udGV4dF9tZW51LnJlZ1BLAQIUAxQAAAAIAAAAnF16KDqjZQEAAJ4EAAA7AAAAAAAAAAAAAACkAVdk
#AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU2hvd19Nb3JlX09wdGlvbnNfQ29udGV4dF9NZW51LnJlZ1BLAQIUAxQAAAAIAAAAnF3Ox81+sgAAADgBAAAoAAAAAAAAAAAAAACkARVmAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU25hcF9Bc3Npc3QucmVnUEsBAhQDFAAAAAgAAACcXYUUoqEVAQAASAIAACkAAAAAAAAAAAAAAKQBDWcDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TbmFwX0xheW91dHMucmVnUEsBAhQDFAAAAAgAAACcXQsCa5fEAAAAUgEA
#ACsAAAAAAAAAAAAAAKQBaWgDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TdGFydF9BbGxfQXBwcy5yZWdQSwECFAMUAAAACAAAAJxd05KiEbQAAAAyAQAALgAAAAAAAAAAAAAApAF2aQMAUmVnZmlsZXMvU3lzcHJlcC9EaXNhYmxlX1N0YXJ0X1JlY29tbWVuZGVkLnJlZ1BLAQIUAxQAAAAIAAAAnF1XEvo90AAAAFABAAArAAAAAAAAAAAAAACkAXZqAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU3RhcnRfV2ViVmlldzIucmVnUEsBAhQDFAAAAAgAAACcXa9o
#5yXpAAAAwgEAACoAAAAAAAAAAAAAAKQBj2sDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TdGFydHVwX0RlbGF5LnJlZ1BLAQIUAxQAAAAIAAAAnF3o0E3enQAAAPIAAAAxAAAAAAAAAAAAAACkAcBsAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU3RpY2t5X0tleXNfU2hvcnRjdXQucmVnUEsBAhQDFAAAAAgAAACcXfHPn6bUAAAAhgEAACoAAAAAAAAAAAAAAKQBrG0DAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9TdG9yYWdlX1NlbnNlLnJlZ1BLAQIUAxQA
#AAAIAAAAnF000J6M5wAAAMQBAAA1AAAAAAAAAAAAAACkAchuAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfU3RvcmVfU2VhcmNoX1N1Z2dlc3Rpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF36KXcu6QQAAPoWAAAmAAAAAAAAAAAAAACkAQJwAwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfVGVsZW1ldHJ5LnJlZ1BLAQIUAxQAAAAIAAAAnF3FiXXCugAAAEoBAAApAAAAAAAAAAAAAACkAS91AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfVHJhbnNwYXJlbmN5LnJl
#Z1BLAQIUAxQAAAAIAAAAnF0CJmP9/AAAAMQBAAAoAAAAAAAAAAAAAACkATB2AwBSZWdmaWxlcy9TeXNwcmVwL0Rpc2FibGVfVXBkYXRlX0FTQVAucmVnUEsBAhQDFAAAAAgAAACcXWYikBWXAAAA8AAAACwAAAAAAAAAAAAAAKQBcncDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9XaW5kb3dfU25hcHBpbmcucmVnUEsBAhQDFAAAAAgAAACcXQffW/ttBAAAkBoAADAAAAAAAAAAAAAAAKQBU3gDAFJlZ2ZpbGVzL1N5c3ByZXAvRGlzYWJsZV9XaW5kb3dzX1N1Z2dl
#c3Rpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF2/81pLJgEAAHoEAAAlAAAAAAAAAAAAAACkAQ59AwBSZWdmaWxlcy9TeXNwcmVwL0VuYWJsZV9EYXJrX01vZGUucmVnUEsBAhQDFAAAAAgAAACcXbk/+csdAQAAXgIAAC0AAAAAAAAAAAAAAKQBd34DAFJlZ2ZpbGVzL1N5c3ByZXAvRW5hYmxlX0Rlc2t0b3BfU3BvdGxpZ2h0LnJlZ1BLAQIUAxQAAAAIAAAAnF12yWT0yQAAAHIBAAAkAAAAAAAAAAAAAACkAd9/AwBSZWdmaWxlcy9TeXNwcmVwL0VuYWJsZV9FbmRfVGFz
#ay5yZWdQSwECFAMUAAAACAAAAJxdyfxTTSkCAADWBQAALQAAAAAAAAAAAAAApAHqgAMAUmVnZmlsZXMvU3lzcHJlcC9FbmFibGVfTGFzdF9BY3RpdmVfQ2xpY2sucmVnUEsBAhQDFAAAAAgAAACcXfA5Bt7uAAAAjgIAACsAAAAAAAAAAAAAAKQBXoMDAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV8zRF9PYmplY3RzX0ZvbGRlci5yZWdQSwECFAMUAAAACAAAAJxd5eyETSoBAAB4AgAAMAAAAAAAAAAAAAAApAGVhAMAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX0Rlc2t0b3Bf
#U3BvdGxpZ2h0X0ljb24ucmVnUEsBAhQDFAAAAAgAAACcXc7gfkS1AAAAPAEAACcAAAAAAAAAAAAAAKQBDYYDAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV9Ecml2ZV9MZXR0ZXJzLnJlZ1BLAQIUAxQAAAAIAAAAnF2az2C6WQIAAGwHAAAvAAAAAAAAAAAAAACkAQeHAwBSZWdmaWxlcy9TeXNwcmVwL0hpZGVfR2FsbGVyeV9mcm9tX0V4cGxvcmVyLnJlZ1BLAQIUAxQAAAAIAAAAnF3GMMOriAIAAJoIAAAsAAAAAAAAAAAAAACkAa2JAwBSZWdmaWxlcy9TeXNwcmVwL0hp
#ZGVfSG9tZV9mcm9tX0V4cGxvcmVyLnJlZ1BLAQIUAxQAAAAIAAAAnF2/igqb6gAAAI4CAAAmAAAAAAAAAAAAAACkAX+MAwBSZWdmaWxlcy9TeXNwcmVwL0hpZGVfTXVzaWNfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF0F+QKyWgIAAHYHAAApAAAAAAAAAAAAAACkAa2NAwBSZWdmaWxlcy9TeXNwcmVwL0hpZGVfT25lZHJpdmVfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF12AnfsFgEAANwCAAAoAAAAAAAAAAAAAACkAU6QAwBSZWdmaWxlcy9TeXNwcmVwL0hp
#ZGVfU2VhcmNoX1Rhc2tiYXIucmVnUEsBAhQDFAAAAAgAAACcXa+OisrSAAAAigEAADAAAAAAAAAAAAAAAKQBqpEDAFJlZ2ZpbGVzL1N5c3ByZXAvSGlkZV9TdGFydF9Vc2VyX0luZm9ybWF0aW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF3NQc4kyAAAAFQBAAApAAAAAAAAAAAAAACkAcqSAwBSZWdmaWxlcy9TeXNwcmVwL0hpZGVfVGFic19Jbl9BbHRfVGFiLnJlZ1BLAQIUAxQAAAAIAAAAnF207i56uwAAAEgBAAAqAAAAAAAAAAAAAACkAdmTAwBSZWdmaWxlcy9TeXNw
#cmVwL0hpZGVfVGFza3ZpZXdfVGFza2Jhci5yZWdQSwECFAMUAAAACAAAAJxd/H3ZtucAAACAAQAAWgAAAAAAAAAAAAAApAHclAMAUmVnZmlsZXMvU3lzcHJlcC9IaWRlX2R1cGxpY2F0ZV9yZW1vdmFibGVfZHJpdmVzX2Zyb21fbmF2aWdhdGlvbl9wYW5lX29mX0ZpbGVfRXhwbG9yZXIucmVnUEsBAhQDFAAAAAgAAACcXTmL1duzAAAANAEAADYAAAAAAAAAAAAAAKQBO5YDAFJlZ2ZpbGVzL1N5c3ByZXAvTGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fRG93bmxvYWRz
#LnJlZ1BLAQIUAxQAAAAIAAAAnF1PatpGswAAADQBAAAxAAAAAAAAAAAAAACkAUKXAwBSZWdmaWxlcy9TeXNwcmVwL0xhdW5jaF9GaWxlX0V4cGxvcmVyX1RvX0hvbWUucmVnUEsBAhQDFAAAAAgAAACcXfkhGL6zAAAANAEAADUAAAAAAAAAAAAAAKQBRJgDAFJlZ2ZpbGVzL1N5c3ByZXAvTGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fT25lRHJpdmUucmVnUEsBAhQDFAAAAAgAAACcXZRPuzqzAAAANAEAADQAAAAAAAAAAAAAAKQBSpkDAFJlZ2ZpbGVzL1N5c3ByZXAv
#TGF1bmNoX0ZpbGVfRXhwbG9yZXJfVG9fVGhpc19QQy5yZWdQSwECFAMUAAAACAAAAJxdiAaVt7kAAAA+AQAAKQAAAAAAAAAAAAAApAFPmgMAUmVnZmlsZXMvU3lzcHJlcC9NTVRhc2tiYXJNb2RlX0FjdGl2ZS5yZWdQSwECFAMUAAAACAAAAJxdJcL7VrgAAAA+AQAAJgAAAAAAAAAAAAAApAFPmwMAUmVnZmlsZXMvU3lzcHJlcC9NTVRhc2tiYXJNb2RlX0FsbC5yZWdQSwECFAMUAAAACAAAAJxdUyP0y7kAAAA+AQAALgAAAAAAAAAAAAAApAFLnAMAUmVnZmlsZXMv
#U3lzcHJlcC9NTVRhc2tiYXJNb2RlX01haW5fQWN0aXZlLnJlZ1BLAQIUAxQAAAAIAAAAnF0QQJ3FCwEAAPwBAAAoAAAAAAAAAAAAAACkAVCdAwBSZWdmaWxlcy9TeXNwcmVwL1ByZXZlbnRfQXV0b19SZWJvb3QucmVnUEsBAhQDFAAAAAgAAACcXRZkr1jGAAAAVAEAACwAAAAAAAAAAAAAAKQBoZ4DAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd18yMF9UYWJzX0luX0FsdF9UYWIucmVnUEsBAhQDFAAAAAgAAACcXbugwbnIAAAAVAEAACsAAAAAAAAAAAAAAKQBsZ8DAFJl
#Z2ZpbGVzL1N5c3ByZXAvU2hvd18zX1RhYnNfSW5fQWx0X1RhYi5yZWdQSwECFAMUAAAACAAAAJxdYIWgxcgAAABUAQAAKwAAAAAAAAAAAAAApAHCoAMAUmVnZmlsZXMvU3lzcHJlcC9TaG93XzVfVGFic19Jbl9BbHRfVGFiLnJlZ1BLAQIUAxQAAAAIAAAAnF14q7y8tQAAADwBAAAtAAAAAAAAAAAAAACkAdOhAwBSZWdmaWxlcy9TeXNwcmVwL1Nob3dfRHJpdmVfTGV0dGVyc19GaXJzdC5yZWdQSwECFAMUAAAACAAAAJxdYyQQpbQAAAA8AQAALAAAAAAAAAAAAAAA
#pAHTogMAUmVnZmlsZXMvU3lzcHJlcC9TaG93X0RyaXZlX0xldHRlcnNfTGFzdC5yZWdQSwECFAMUAAAACAAAAJxdlMoX6bUAAAA6AQAAOQAAAAAAAAAAAAAApAHRowMAUmVnZmlsZXMvU3lzcHJlcC9TaG93X0V4dGVuc2lvbnNfRm9yX0tub3duX0ZpbGVfVHlwZXMucmVnUEsBAhQDFAAAAAgAAACcXeJNHkavAAAAMAEAACgAAAAAAAAAAAAAAKQB3aQDAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd19IaWRkZW5fRm9sZGVycy5yZWdQSwECFAMUAAAACAAAAJxdFcUfOLUA
#AAA8AQAANQAAAAAAAAAAAAAApAHSpQMAUmVnZmlsZXMvU3lzcHJlcC9TaG93X05ldHdvcmtfRHJpdmVfTGV0dGVyc19GaXJzdC5yZWdQSwECFAMUAAAACAAAAJxdl3GcCRcBAADcAgAAJAAAAAAAAAAAAAAApAHapgMAUmVnZmlsZXMvU3lzcHJlcC9TaG93X1NlYXJjaF9Cb3gucmVnUEsBAhQDFAAAAAgAAACcXaY4OnMXAQAA3AIAACUAAAAAAAAAAAAAAKQBM6gDAFJlZ2ZpbGVzL1N5c3ByZXAvU2hvd19TZWFyY2hfSWNvbi5yZWdQSwECFAMUAAAACAAAAJxdR0vR
#lhcBAADcAgAALwAAAAAAAAAAAAAApAGNqQMAUmVnZmlsZXMvU3lzcHJlcC9TaG93X1NlYXJjaF9JY29uX0FuZF9MYWJlbC5yZWdQSwECFAMUAAAACAAAAJxddGGd1tsAAAAEAgAAKwAAAAAAAAAAAAAApAHxqgMAUmVnZmlsZXMvU3lzcHJlcC9TdGFydF9BbGxBcHBzX0NhdGVnb3J5LnJlZ1BLAQIUAxQAAAAIAAAAnF2pTZHJ3QAAAAQCAAAnAAAAAAAAAAAAAACkARWsAwBSZWdmaWxlcy9TeXNwcmVwL1N0YXJ0X0FsbEFwcHNfR3JpZC5yZWdQSwECFAMUAAAACAAA
#AJxdzjiF6N0AAAAEAgAAJwAAAAAAAAAAAAAApAE3rQMAUmVnZmlsZXMvU3lzcHJlcC9TdGFydF9BbGxBcHBzX0xpc3QucmVnUEsBAhQDFAAAAAgAAACcXbk/+csdAQAAXgIAADIAAAAAAAAAAAAAAKQBWa4DAFJlZ2ZpbGVzL1N5c3ByZXAvVW5kby9FbmFibGVfRGVza3RvcF9TcG90bGlnaHQucmVnUEsBAhQDFAAAAAgAAACcXXn4QA7iAAAAegEAADUAAAAAAAAAAAAAAKQBxq8DAFJlZ2ZpbGVzL1N5c3ByZXAvVW5kby9TaG93X0Rlc2t0b3BfU3BvdGxpZ2h0X0lj
#b24ucmVnUEsBAhQDFAAAAAgAAACcXbzs5hOxAAAAGgEAACYAAAAAAAAAAAAAAKQB+7ADAFJlZ2ZpbGVzL1VuZG8vQWxpZ25fVGFza2Jhcl9DZW50ZXIucmVnUEsBAhQDFAAAAAgAAACcXXdzbQP5AAAAxAEAACMAAAAAAAAAAAAAAKQB8LEDAFJlZ2ZpbGVzL1VuZG8vQWxsb3dfQXV0b19SZWJvb3QucmVnUEsBAhQDFAAAAAgAAACcXcUsK5a6AAAAKAEAACQAAAAAAAAAAAAAAKQBKrMDAFJlZ2ZpbGVzL1VuZG8vQWxsb3dfRWRnZV9TdGFydHVwLnJlZ1BLAQIUAxQA
#AAAIAAAAnF2+ZXIA0QAAAHABAAAiAAAAAAAAAAAAAACkASa0AwBSZWdmaWxlcy9VbmRvL0Rpc2FibGVfRW5kX1Rhc2sucmVnUEsBAhQDFAAAAAgAAACcXVbQoVIvAQAAbgIAACsAAAAAAAAAAAAAAKQBN7UDAFJlZ2ZpbGVzL1VuZG8vRGlzYWJsZV9MYXN0X0FjdGl2ZV9DbGljay5yZWdQSwECFAMUAAAACAAAAJxdvyul7IABAAC2BgAAIgAAAAAAAAAAAAAApAGvtgMAUmVnZmlsZXMvVW5kby9FbmFibGVfQUlfUmVjYWxsLnJlZ1BLAQIUAxQAAAAIAAAAnF0wG6Ft
#tQAAABYBAAAuAAAAAAAAAAAAAACkAW+4AwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9BSV9TZXJ2aWNlX0F1dG9fU3RhcnQucmVnUEsBAhQDFAAAAAgAAACcXbQlNuusAAAAFgEAACMAAAAAAAAAAAAAAKQBcLkDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0FuaW1hdGlvbnMucmVnUEsBAhQDFAAAAAgAAACcXTBEgwHbAAAACAIAACgAAAAAAAAAAAAAAKQBXboDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0JhY2tncm91bmRfQXBwcy5yZWdQSwECFAMUAAAACAAAAJxdpwEF5hcB
#AACGAgAALwAAAAAAAAAAAAAApAF+uwMAUmVnZmlsZXMvVW5kby9FbmFibGVfQmluZ19Db3J0YW5hX0luX1NlYXJjaC5yZWdQSwECFAMUAAAACAAAAJxdTT9Q4K0AAAAWAQAAMgAAAAAAAAAAAAAApAHivAMAUmVnZmlsZXMvVW5kby9FbmFibGVfQml0bG9ja2VyX0F1dG9fRW5jcnlwdGlvbi5yZWdQSwECFAMUAAAACAAAAJxdmX9+wvgAAAB4AgAAJAAAAAAAAAAAAAAApAHfvQMAUmVnZmlsZXMvVW5kby9FbmFibGVfQnJhdmVfQmxvYXQucmVnUEsBAhQDFAAAAAgA
#AACcXYaYEa/qAAAAVAIAACUAAAAAAAAAAAAAAKQBGb8DAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0NoYXRfVGFza2Jhci5yZWdQSwECFAMUAAAACAAAAJxdM0lllG4BAABEBAAAKwAAAAAAAAAAAAAApAFGwAMAUmVnZmlsZXMvVW5kby9FbmFibGVfQ2hyb21lX0FJX0ZlYXR1cmVzLnJlZ1BLAQIUAxQAAAAIAAAAnF0YKZ/L6gEAANIGAAAgAAAAAAAAAAAAAACkAf3BAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9Db3BpbG90LnJlZ1BLAQIUAxQAAAAIAAAAnF3CouuX/QAA
#AJICAAAcAAAAAAAAAAAAAACkASXEAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9EVlIucmVnUEsBAhQDFAAAAAgAAACcXQI0Y/vkAAAAkgEAADMAAAAAAAAAAAAAAKQBXMUDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0RlZmVuZGVyX1NhbXBsZV9TdWJtaXNzaW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF2dwQGiAAEAAO4BAAAuAAAAAAAAAAAAAACkAZHGAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9EZWxpdmVyeV9PcHRpbWl6YXRpb24ucmVnUEsBAhQDFAAAAAgAAACcXcI+ZHEe
#AQAAWgIAACoAAAAAAAAAAAAAAKQB3ccDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0Rlc2t0b3BfU3BvdGxpZ2h0LnJlZ1BLAQIUAxQAAAAIAAAAnF0rFE8pwAEAAKgEAAAxAAAAAAAAAAAAAACkAUPJAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9EZXZpY2VfQXV0b19BcHBfRG93bmxvYWQucmVnUEsBAhQDFAAAAAgAAACcXUdm0ysMAQAAAgMAACcAAAAAAAAAAAAAAKQBUssDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0RyaXZlcl9VcGRhdGVzLnJlZ1BLAQIUAxQAAAAIAAAA
#nF1Pace+cgEAALwDAAApAAAAAAAAAAAAAACkAaPMAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9FZGdlX0FJX0ZlYXR1cmVzLnJlZ1BLAQIUAxQAAAAIAAAAnF3nC2bl5AEAAEoFAAAxAAAAAAAAAAAAAACkAVzOAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9FZGdlX0Fkc19BbmRfU3VnZ2VzdGlvbnMucmVnUEsBAhQDFAAAAAgAAACcXfQvF9ijAAAALgEAADIAAAAAAAAAAAAAAKQBj9ADAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0VuaGFuY2VfUG9pbnRlcl9QcmVjaXNpb24u
#cmVnUEsBAhQDFAAAAAgAAACcXRTmdLXEAAAAUAEAACwAAAAAAAAAAAAAAKQBgtEDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0V4cGxvcmVyX1ByZWxvYWRpbmcucmVnUEsBAhQDFAAAAAgAAACcXUNriry7AAAAOgEAACUAAAAAAAAAAAAAAKQBkNIDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0Zhc3RfU3RhcnR1cC5yZWdQSwECFAMUAAAACAAAAJxdZWYXnMEAAABgAQAAJwAAAAAAAAAAAAAApAGO0wMAUmVnZmlsZXMvVW5kby9FbmFibGVfRmluZF9NeV9EZXZpY2UucmVn
#UEsBAhQDFAAAAAgAAACcXWoC4lFWAQAAGAQAAC0AAAAAAAAAAAAAAKQBlNQDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0dhbWVfQmFyX0ludGVncmF0aW9uLnJlZ1BLAQIUAxQAAAAIAAAAnF2LR35NhwEAAKoHAAA0AAAAAAAAAAAAAACkATXWAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9HaXZlX2FjY2Vzc190b19jb250ZXh0X21lbnUucmVnUEsBAhQDFAAAAAgAAACcXQznBFfxAAAAVgIAADsAAAAAAAAAAAAAAKQBDtgDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0luY2x1
#ZGVfaW5fbGlicmFyeV9pbl9jb250ZXh0X21lbnUucmVnUEsBAhQDFAAAAAgAAACcXfQi+i7QAAAAlAEAACMAAAAAAAAAAAAAAKQBWNkDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0xpZ2h0X01vZGUucmVnUEsBAhQDFAAAAAgAAACcXV/BAYesAAAAHgEAACoAAAAAAAAAAAAAAKQBadoDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX0xvY2F0aW9uX1NlcnZpY2VzLnJlZ1BLAQIUAxQAAAAIAAAAnF0GrrEKqAAAAA4BAAAkAAAAAAAAAAAAAACkAV3bAwBSZWdmaWxlcy9VbmRv
#L0VuYWJsZV9Mb2NrX1NjcmVlbi5yZWdQSwECFAMUAAAACAAAAJxdrTrwMyUBAABsAgAAKAAAAAAAAAAAAAAApAFH3AMAUmVnZmlsZXMvVW5kby9FbmFibGVfTG9ja3NjcmVlbl9UaXBzLnJlZ1BLAQIUAxQAAAAIAAAAnF2TjtqI1AAAAHwBAAAyAAAAAAAAAAAAAACkAbLdAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9Nb2Rlcm5fU3RhbmRieV9OZXR3b3JraW5nLnJlZ1BLAQIUAxQAAAAIAAAAnF3fq0QZnwAAAPYAAAAsAAAAAAAAAAAAAACkAdbeAwBSZWdmaWxlcy9V
#bmRvL0VuYWJsZV9Ob3RlcGFkX0FJX0ZlYXR1cmVzLnJlZ1BLAQIUAxQAAAAIAAAAnF245UA8ugAAADIBAAAmAAAAAAAAAAAAAACkAb/fAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9Ob3RpZmljYXRpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF0QAjcx6QAAAP4BAAAqAAAAAAAAAAAAAACkAb3gAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9QYWludF9BSV9GZWF0dXJlcy5yZWdQSwECFAMUAAAACAAAAJxd+t9KB/AAAADCAQAALAAAAAAAAAAAAAAApAHu4QMAUmVnZmlsZXMv
#VW5kby9FbmFibGVfUGhvbmVfTGlua19Jbl9TdGFydC5yZWdQSwECFAMUAAAACAAAAJxd/z5Yq+AAAACEAQAAKQAAAAAAAAAAAAAApAEo4wMAUmVnZmlsZXMvVW5kby9FbmFibGVfU2V0dGluZ3NfMzY1X0Fkcy5yZWdQSwECFAMUAAAACAAAAJxdxd3fhbwAAAA2AQAAJgAAAAAAAAAAAAAApAFP5AMAUmVnZmlsZXMvVW5kby9FbmFibGVfU2V0dGluZ3NfSG9tZS5yZWdQSwECFAMUAAAACAAAAJxdFTTjSsgAAAA0AQAALgAAAAAAAAAAAAAApAFP5QMAUmVnZmlsZXMv
#VW5kby9FbmFibGVfU2hhcmVfaW5fY29udGV4dF9tZW51LnJlZ1BLAQIUAxQAAAAIAAAAnF3LWJUguwAAADYBAAAkAAAAAAAAAAAAAACkAWPmAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9TbmFwX0Fzc2lzdC5yZWdQSwECFAMUAAAACAAAAJxd48D2sBcBAABEAgAAJQAAAAAAAAAAAAAApAFg5wMAUmVnZmlsZXMvVW5kby9FbmFibGVfU25hcF9MYXlvdXRzLnJlZ1BLAQIUAxQAAAAIAAAAnF1hqeTa2QAAABgCAAAnAAAAAAAAAAAAAACkAbroAwBSZWdmaWxlcy9VbmRv
#L0VuYWJsZV9TdGFydF9BbGxfQXBwcy5yZWdQSwECFAMUAAAACAAAAJxdZCq4koIBAAAEBQAAKgAAAAAAAAAAAAAApAHY6QMAUmVnZmlsZXMvVW5kby9FbmFibGVfU3RhcnRfUmVjb21tZW5kZWQucmVnUEsBAhQDFAAAAAgAAACcXZ5J2S3FAAAANgEAACcAAAAAAAAAAAAAAKQBousDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1N0YXJ0X1dlYlZpZXcyLnJlZ1BLAQIUAxQAAAAIAAAAnF2HfVbw4QAAAJwBAAAmAAAAAAAAAAAAAACkAazsAwBSZWdmaWxlcy9VbmRvL0Vu
#YWJsZV9TdGFydHVwX0RlbGF5LnJlZ1BLAQIUAxQAAAAIAAAAnF0CxDurngAAAPAAAAAtAAAAAAAAAAAAAACkAdHtAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9TdGlja3lfS2V5c19TaG9ydGN1dC5yZWdQSwECFAMUAAAACAAAAJxdCXG4htEAAACCAQAAJgAAAAAAAAAAAAAApAG67gMAUmVnZmlsZXMvVW5kby9FbmFibGVfU3RvcmFnZV9TZW5zZS5yZWdQSwECFAMUAAAACAAAAJxdZvNfZ+oAAADAAQAAMQAAAAAAAAAAAAAApAHP7wMAUmVnZmlsZXMvVW5kby9FbmFi
#bGVfU3RvcmVfU2VhcmNoX1N1Z2dlc3Rpb25zLnJlZ1BLAQIUAxQAAAAIAAAAnF0tvRawEwUAACIXAAAiAAAAAAAAAAAAAACkAQjxAwBSZWdmaWxlcy9VbmRvL0VuYWJsZV9UZWxlbWV0cnkucmVnUEsBAhQDFAAAAAgAAACcXdLGpfm9AAAASAEAACUAAAAAAAAAAAAAAKQBW/YDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1RyYW5zcGFyZW5jeS5yZWdQSwECFAMUAAAACAAAAJxdNr+Cv/wAAADCAQAAJAAAAAAAAAAAAAAApAFb9wMAUmVnZmlsZXMvVW5kby9FbmFibGVf
#VXBkYXRlX0FTQVAucmVnUEsBAhQDFAAAAAgAAACcXaETAp7QAAAAqgEAAC8AAAAAAAAAAAAAAKQBmfgDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1cxMV9TdHlsZV9Db250ZXh0X01lbnUucmVnUEsBAhQDFAAAAAgAAACcXYHJRTaaAAAA7gAAACgAAAAAAAAAAAAAAKQBtvkDAFJlZ2ZpbGVzL1VuZG8vRW5hYmxlX1dpbmRvd19TbmFwcGluZy5yZWdQSwECFAMUAAAACAAAAJxd8imLlHkEAADqGgAALAAAAAAAAAAAAAAApAGW+gMAUmVnZmlsZXMvVW5kby9FbmFibGVf
#V2luZG93c19TdWdnZXN0aW9ucy5yZWdQSwECFAMUAAAACAAAAJxdu563x7wAAAA4AQAANgAAAAAAAAAAAAAApAFZ/wMAUmVnZmlsZXMvVW5kby9IaWRlX0V4dGVuc2lvbnNfRm9yX0tub3duX0ZpbGVfVHlwZXMucmVnUEsBAhQDFAAAAAgAAACcXZ6Xt062AAAALgEAACUAAAAAAAAAAAAAAKQBaQAEAFJlZ2ZpbGVzL1VuZG8vSGlkZV9IaWRkZW5fRm9sZGVycy5yZWdQSwECFAMUAAAACAAAAJxdWLtfx1sCAADsEQAAMgAAAAAAAAAAAAAApAFiAQQAUmVnZmlsZXMv
#VW5kby9SZW1vdmVfQWxsX0ZvbGRlcnNfVW5kZXJfVGhpc19QQy5yZWdQSwECFAMUAAAACAAAAJxdfqk52PQAAACiAgAAKAAAAAAAAAAAAAAApAENBAQAUmVnZmlsZXMvVW5kby9TaG93XzNEX09iamVjdHNfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF06bhtY5AAAAHgBAAAtAAAAAAAAAAAAAACkAUcFBABSZWdmaWxlcy9VbmRvL1Nob3dfRGVza3RvcF9TcG90bGlnaHRfSWNvbi5yZWdQSwECFAMUAAAACAAAAJxd0jZidboAAAA6AQAAKQAAAAAAAAAAAAAApAF2
#BgQAUmVnZmlsZXMvVW5kby9TaG93X0RyaXZlX0xldHRlcnNfTGFzdC5yZWdQSwECFAMUAAAACAAAAJxd686B6hICAAC4BQAAKgAAAAAAAAAAAAAApAF3BwQAUmVnZmlsZXMvVW5kby9TaG93X0dhbGxlcnlfaW5fRXhwbG9yZXIucmVnUEsBAhQDFAAAAAgAAACcXX3Z1Z4oAgAA2gUAACcAAAAAAAAAAAAAAKQB0QkEAFJlZ2ZpbGVzL1VuZG8vU2hvd19Ib21lX2luX0V4cGxvcmVyLnJlZ1BLAQIUAxQAAAAIAAAAnF2oRlxN8AAAAKICAAAjAAAAAAAAAAAAAACkAT4M
#BABSZWdmaWxlcy9VbmRvL1Nob3dfTXVzaWNfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF0nZ4AUFQIAAMAFAAAmAAAAAAAAAAAAAACkAW8NBABSZWdmaWxlcy9VbmRvL1Nob3dfT25lZHJpdmVfRm9sZGVyLnJlZ1BLAQIUAxQAAAAIAAAAnF2CX6lR3QAAAIgBAAAtAAAAAAAAAAAAAACkAcgPBABSZWdmaWxlcy9VbmRvL1Nob3dfU3RhcnRfVXNlcl9JbmZvcm1hdGlvbi5yZWdQSwECFAMUAAAACAAAAJxd33NLGMQAAABGAQAAJwAAAAAAAAAAAAAApAHwEAQAUmVn
#ZmlsZXMvVW5kby9TaG93X1Rhc2t2aWV3X1Rhc2tiYXIucmVnUEsBAhQDFAAAAAgAAACcXdxyAkD8AAAApgEAAFUAAAAAAAAAAAAAAKQB+REEAFJlZ2ZpbGVzL1VuZG8vU2hvd19kdXBsaWNhdGVfcmVtb3ZhYmxlX2RyaXZlc19pbl9uYXZpZ2F0aW9uX3BhbmVfb2ZfRmlsZV9FeHBsb3Jlci5yZWdQSwECFAMUAAAACAAAAJxdprW/Vr0EAAA4GgAAGAAAAAAAAAAAAAAApAFoEwQAU2NoZW1hcy9BYm91dFdpbmRvdy54YW1sUEsBAhQDFAAAAAgAAACcXar+RbszBgAA
#2hsAAB8AAAAAAAAAAAAAAKQBWxgEAFNjaGVtYXMvQXBwU2VsZWN0aW9uV2luZG93LnhhbWxQSwECFAMUAAAACAAAAJxdFWLNBagHAAAsJgAAHwAAAAAAAAAAAAAApAHLHgQAU2NoZW1hcy9BcHBseUNoYW5nZXNXaW5kb3cueGFtbFBLAQIUAxQAAAAIAAAAnF3EoddmVwIAAJwGAAAXAAAAAAAAAAAAAACkAbAmBABTY2hlbWFzL0J1YmJsZUhpbnQueGFtbFBLAQIUAxQAAAAIAAAAnF355n185gIAAEcJAAAlAAAAAAAAAAAAAACkATwpBABTY2hlbWFzL0ltcG9ydEV4
#cG9ydENvbmZpZ1dpbmRvdy54YW1sUEsBAhQDFAAAAAgAAACcXevjr1IBJAAACUkBABcAAAAAAAAAAAAAAKQBZSwEAFNjaGVtYXMvTWFpbldpbmRvdy54YW1sUEsBAhQDFAAAAAgAAACcXRV8rM71AwAA6Q8AABcAAAAAAAAAAAAAAKQBm1AEAFNjaGVtYXMvTWVzc2FnZUJveC54YW1sUEsBAhQDFAAAAAgAAACcXexWWh3ECgAAgl8AACAAAAAAAAAAAAAAAKQBxVQEAFNjaGVtYXMvUmVzdG9yZUJhY2t1cFdpbmRvdy54YW1sUEsBAhQDFAAAAAgAAACcXRQcl3qsBAAA
#ShQAABsAAAAAAAAAAAAAAKQBx18EAFNjaGVtYXMvU2V0dGluZ3NXaW5kb3cueGFtbFBLAQIUAxQAAAAIAAAAnF3OuhLRABEAAG6aAAAZAAAAAAAAAAAAAACkAaxkBABTY2hlbWFzL1NoYXJlZFN0eWxlcy54YW1sUEsBAhQDFAAAAAgAAACcXXW5IIohAgAAngQAACcAAAAAAAAAAAAAAKQB43UEAFNjcmlwdHMvQXBwUmVtb3ZhbC9HZXQtUHJpbWFyeUFwcElkLnBzMVBLAQIUAxQAAAAIAAAAnF02TX5THwoAADscAAAuAAAAAAAAAAAAAACkAUl4BABTY3JpcHRzL0Fw
#cFJlbW92YWwvR2V0LVdpbmdldEluc3RhbGxlZEFwcHMucHMxUEsBAhQDFAAAAAgAAACcXRVwkeFmCQAAKiEAAC0AAAAAAAAAAAAAAKQBtIIEAFNjcmlwdHMvQXBwUmVtb3ZhbC9JbnZva2UtRm9yY2VSZW1vdmVFZGdlLnBzMVBLAQIUAxQAAAAIAAAAnF0Dx3kQ2QQAAEULAAAlAAAAAAAAAAAAAACkAWWMBABTY3JpcHRzL0FwcFJlbW92YWwvUmVtb3ZlLUNvcGlsb3QucHMxUEsBAhQDFAAAAAgAAACcXSMknZCPBAAA4goAACIAAAAAAAAAAAAAAKQBgZEEAFNjcmlw
#dHMvQXBwUmVtb3ZhbC9SZW1vdmUtRWRnZS5wczFQSwECFAMUAAAACAAAAJxdiZJVrWMHAADpEwAAJgAAAAAAAAAAAAAApAFQlgQAU2NyaXB0cy9BcHBSZW1vdmFsL1JlbW92ZS1PbmVEcml2ZS5wczFQSwECFAMUAAAACAAAAJxdvNzVAPwhAABvgAAAKgAAAAAAAAAAAAAApAH3nQQAU2NyaXB0cy9BcHBSZW1vdmFsL1JlbW92ZS1TZWxlY3RlZEFwcHMucHMxUEsBAhQDFAAAAAgAAACcXfGP1sBOBgAAhhAAACsAAAAAAAAAAAAAAKQBO8AEAFNjcmlwdHMvQXBwUmVt
#b3ZhbC9UZXN0LUFwcEluV2luZ2V0TGlzdC5wczFQSwECFAMUAAAACAAAAJxd59SLP3UBAAB5AgAANAAAAAAAAAAAAAAApAHSxgQAU2NyaXB0cy9BcHBSZW1vdmFsL1Rlc3QtQ2hyb21pdW1Vbmluc3RhbGxTdWNjZXNzLnBzMVBLAQIUAxQAAAAIAAAAnF0VJyQfIAIAAI4EAAAiAAAAAAAAAAAAAACkAZnIBABTY3JpcHRzL0NMSS9TaG93LUNsaUFwcFJlbW92YWwucHMxUEsBAhQDFAAAAAgAAACcXSW6LZyUAgAAyAYAADQAAAAAAAAAAAAAAKQB+coEAFNjcmlwdHMv
#Q0xJL1Nob3ctQ2xpRGVmYXVsdE1vZGVBcHBSZW1vdmFsT3B0aW9ucy5wczFQSwECFAMUAAAACAAAAJxdzfinvtcCAABwBwAAKgAAAAAAAAAAAAAApAHfzQQAU2NyaXB0cy9DTEkvU2hvdy1DbGlEZWZhdWx0TW9kZU9wdGlvbnMucHMxUEsBAhQDFAAAAAgAAACcXZ1V5rk5AQAAVQIAACgAAAAAAAAAAAAAAKQB/tAEAFNjcmlwdHMvQ0xJL1Nob3ctQ2xpTGFzdFVzZWRTZXR0aW5ncy5wczFQSwECFAMUAAAACAAAAJxdnnvdlzYCAAANBQAAIwAAAAAAAAAAAAAApAF9
#0gQAU2NyaXB0cy9DTEkvU2hvdy1DbGlNZW51T3B0aW9ucy5wczFQSwECFAMUAAAACAAAAJxd0EkwooIBAADRAgAAIgAAAAAAAAAAAAAApAH01AQAU2NyaXB0cy9DTEkvU2hvdy1Db25zb2xlV2luZG93LnBzMVBLAQIUAxQAAAAIAAAAnF1Yt2KQnAEAALwCAAAgAAAAAAAAAAAAAACkAbbWBABTY3JpcHRzL0NMSS9XYWl0LUZvcktleVByZXNzLnBzMVBLAQIUAxQAAAAIAAAAnF0i10WN1wAAAEsCAAAfAAAAAAAAAAAAAACkAZDYBABTY3JpcHRzL0NMSS9Xcml0ZS1D
#bGlIZWFkZXIucHMxUEsBAhQDFAAAAAgAAACcXb+QV6t6BQAA0A4AACQAAAAAAAAAAAAAAKQBpNkEAFNjcmlwdHMvQ0xJL1dyaXRlLVBlbmRpbmdDaGFuZ2VzLnBzMVBLAQIUAxQAAAAIAAAAnF2jKjtckQEAAFQDAAA0AAAAAAAAAAAAAACkAWDfBABTY3JpcHRzL0ZlYXR1cmVzL0JhY2t1cC1SZWdpc3RyeUZlYXR1cmVTZWxlY3Rpb24ucHMxUEsBAhQDFAAAAAgAAACcXb5S3yIRDQAANjMAADMAAAAAAAAAAAAAAKQBQ+EEAFNjcmlwdHMvRmVhdHVyZXMvQmFja3Vw
#LVJlZ2lzdHJ5U25hcHNob3RDYXB0dXJlLnBzMVBLAQIUAxQAAAAIAAAAnF0TqotYIwYAAJgUAAApAAAAAAAAAAAAAACkAaXuBABTY3JpcHRzL0ZlYXR1cmVzL0JhY2t1cC1SZWdpc3RyeVN0YXRlLnBzMVBLAQIUAxQAAAAIAAAAnF0o6qhBuwgAAF4gAAAkAAAAAAAAAAAAAACkAQ/1BABTY3JpcHRzL0ZlYXR1cmVzL0ZlYXR1cmUtQWN0aW9ucy5wczFQSwECFAMUAAAACAAAAJxdl6JQ9VcQAABnOwAAKgAAAAAAAAAAAAAApAEM/gQAU2NyaXB0cy9GZWF0dXJlcy9H
#ZXQtQ3VycmVudFR3ZWFrU3RhdGUucHMxUEsBAhQDFAAAAAgAAACcXbW4DhjXBQAA/BMAACgAAAAAAAAAAAAAAKQBqw4FAFNjcmlwdHMvRmVhdHVyZXMvSW1wb3J0LVJlZ2lzdHJ5RmlsZS5wczFQSwECFAMUAAAACAAAAJxdKWwFF1YQAAC2PwAAIwAAAAAAAAAAAAAApAHIFAUAU2NyaXB0cy9GZWF0dXJlcy9JbnZva2UtQ2hhbmdlcy5wczFQSwECFAMUAAAACAAAAJxd+sWoPwcCAADUBAAAKwAAAAAAAAAAAAAApAFfJQUAU2NyaXB0cy9GZWF0dXJlcy9JbnZva2Ut
#UmVzdGFydEV4cGxvcmVyLnBzMVBLAQIUAxQAAAAIAAAAnF0bFB/newUAAFoTAAAuAAAAAAAAAAAAAACkAa8nBQBTY3JpcHRzL0ZlYXR1cmVzL0ludm9rZS1TeXN0ZW1SZXN0b3JlUG9pbnQucHMxUEsBAhQDFAAAAAgAAACcXUx1k2rfBQAAJxIAABwAAAAAAAAAAAAAAKQBdi0FAFNjcmlwdHMvRmVhdHVyZXMvTnVtTG9jay5wczFQSwECFAMUAAAACAAAAJxdQhmchnodAABAhQAALgAAAAAAAAAAAAAApAGPMwUAU2NyaXB0cy9GZWF0dXJlcy9SZWdpc3RyeS1CYWNr
#dXBWYWxpZGF0aW9uLnBzMVBLAQIUAxQAAAAIAAAAnF3QeuWyxBYAAJxwAAAmAAAAAAAAAAAAAACkAVVRBQBTY3JpcHRzL0ZlYXR1cmVzL1JlcGxhY2UtU3RhcnRNZW51LnBzMVBLAQIUAxQAAAAIAAAAnF2LizLHiwwAALExAAAvAAAAAAAAAAAAAACkAV1oBQBTY3JpcHRzL0ZlYXR1cmVzL1Jlc3RvcmUtUmVnaXN0cnlBcHBseVN0YXRlLnBzMVBLAQIUAxQAAAAIAAAAnF2Ib6puMwwAADExAAArAAAAAAAAAAAAAACkATV1BQBTY3JpcHRzL0ZlYXR1cmVzL1Jlc3Rv
#cmUtUmVnaXN0cnlCYWNrdXAucHMxUEsBAhQDFAAAAAgAAACcXewSbwJ/CgAAei8AAC8AAAAAAAAAAAAAAKQBsYEFAFNjcmlwdHMvRmVhdHVyZXMvU2V0LVN0b3JlU2VhcmNoU3VnZ2VzdGlvbnMucHMxUEsBAhQDFAAAAAgAAACcXZULBXpsBgAAoBYAAC0AAAAAAAAAAAAAAKQBfYwFAFNjcmlwdHMvRmVhdHVyZXMvVGVsZW1ldHJ5LVNjaGVkdWxlZFRhc2tzLnBzMVBLAQIUAxQAAAAIAAAAnF2OlC/6NwcAAHMZAAAtAAAAAAAAAAAAAACkATSTBQBTY3JpcHRzL0Zl
#YXR1cmVzL1dpbmRvd3MtT3B0aW9uYWxGZWF0dXJlcy5wczFQSwECFAMUAAAACAAAAJxdsJscUUsCAADeBAAAJwAAAAAAAAAAAAAApAG2mgUAU2NyaXB0cy9GaWxlSU8vR2V0LVZhbGlkYXRlZEFwcExpc3QucHMxUEsBAhQDFAAAAAgAAACcXa0xF0EtCQAAox0AACwAAAAAAAAAAAAAAKQBRp0FAFNjcmlwdHMvRmlsZUlPL0ltcG9ydC1BcHBEZXRhaWxzRnJvbUpzb24ucHMxUEsBAhQDFAAAAAgAAACcXQI+nbZNAQAAUwIAACwAAAAAAAAAAAAAAKQBvaYFAFNjcmlw
#dHMvRmlsZUlPL0ltcG9ydC1BcHBQcmVzZXRzRnJvbUpzb24ucHMxUEsBAhQDFAAAAAgAAACcXY09E0nCAgAA+QUAACYAAAAAAAAAAAAAAKQBVKgFAFNjcmlwdHMvRmlsZUlPL0ltcG9ydC1BcHBzRnJvbUZpbGUucHMxUEsBAhQDFAAAAAgAAACcXfWzOG6aAQAA9AMAACIAAAAAAAAAAAAAAKQBWqsFAFNjcmlwdHMvRmlsZUlPL0ltcG9ydC1Kc29uRmlsZS5wczFQSwECFAMUAAAACAAAAJxdGh7BhEESAAD1PQAAJgAAAAAAAAAAAAAApAE0rQUAU2NyaXB0cy9GaWxl
#SU8vSW1wb3J0LUxhbmd1YWdlRmlsZS5wczFQSwECFAMUAAAACAAAAJxdEyIP1TgCAAD5BAAAIgAAAAAAAAAAAAAApAG5vwUAU2NyaXB0cy9GaWxlSU8vSW1wb3J0LVNldHRpbmdzLnBzMVBLAQIUAxQAAAAIAAAAnF1UixUVUgMAAHkHAAAgAAAAAAAAAAAAAACkATHCBQBTY3JpcHRzL0ZpbGVJTy9TYXZlLVNldHRpbmdzLnBzMVBLAQIUAxQAAAAIAAAAnF3C4cZy8gEAAAsEAAAeAAAAAAAAAAAAAACkAcHFBQBTY3JpcHRzL0ZpbGVJTy9TYXZlLVRvRmlsZS5wczFQ
#SwECFAMUAAAACAAAAJxdV8QWglsDAAAjCwAAKgAAAAAAAAAAAAAApAHvxwUAU2NyaXB0cy9HVUkvQXBwbHktU2V0dGluZ3NUb1VpQ29udHJvbHMucHMxUEsBAhQDFAAAAAgAAACcXWx8epnKAwAAiwsAACkAAAAAAAAAAAAAAKQBkssFAFNjcmlwdHMvR1VJL0F0dGFjaC1TaGlmdENsaWNrQmVoYXZpb3IucHMxUEsBAhQDFAAAAAgAAACcXcPXzN5yAQAAiQIAACYAAAAAAAAAAAAAAKQBo88FAFNjcmlwdHMvR1VJL0dldC1TeXN0ZW1Vc2VzRGFya01vZGUucHMxUEsB
#AhQDFAAAAAgAAACcXco7ccmpGAAAM2wAACcAAAAAAAAAAAAAAKQBWdEFAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctQXBwU2VsZWN0aW9uLnBzMVBLAQIUAxQAAAAIAAAAnF3zdYnz8g8AADBJAAAlAAAAAAAAAAAAAACkAUfqBQBTY3JpcHRzL0dVSS9NYWluV2luZG93LURlcGxveW1lbnQucHMxUEsBAhQDFAAAAAgAAACcXXXB9OL7CgAAYiQAACcAAAAAAAAAAAAAAKQBfPoFAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctTG9jYWxpemF0aW9uLnBzMVBLAQIUAxQAAAAI
#AAAAnF1Me4ZtYwIAABAJAAAlAAAAAAAAAAAAAACkAbwFBgBTY3JpcHRzL0dVSS9NYWluV2luZG93LU5hdmlnYXRpb24ucHMxUEsBAhQDFAAAAAgAAACcXYht9zpSHwAAnIMAACgAAAAAAAAAAAAAAKQBYggGAFNjcmlwdHMvR1VJL01haW5XaW5kb3ctVHdlYWtzQnVpbGRlci5wczFQSwECFAMUAAAACAAAAJxdMx45MbIGAABgGQAAJwAAAAAAAAAAAAAApAH6JwYAU2NyaXB0cy9HVUkvTWFpbldpbmRvdy1XaW5kb3dDaHJvbWUucHMxUEsBAhQDFAAAAAgAAACcXRd2
#pIbCBQAAtA8AADAAAAAAAAAAAAAAAKQB8S4GAFNjcmlwdHMvR1VJL1Jlc3RvcmUtQmFja3VwRGlhbG9nRmVhdHVyZUxpc3RzLnBzMVBLAQIUAxQAAAAIAAAAnF1IC5OA2gcAABsbAAAoAAAAAAAAAAAAAACkAQE1BgBTY3JpcHRzL0dVSS9TZXQtV2luZG93VGhlbWVSZXNvdXJjZXMucHMxUEsBAhQDFAAAAAgAAACcXd/Q0zQwBAAAaQsAACAAAAAAAAAAAAAAAKQBIT0GAFNjcmlwdHMvR1VJL1Nob3ctQWJvdXREaWFsb2cucHMxUEsBAhQDFAAAAAgAAACcXfbBvX84
#CAAAgBkAACcAAAAAAAAAAAAAAKQBj0EGAFNjcmlwdHMvR1VJL1Nob3ctQXBwU2VsZWN0aW9uV2luZG93LnBzMVBLAQIUAxQAAAAIAAAAnF0IwMqaSgwAAJIxAAAfAAAAAAAAAAAAAACkAQxKBgBTY3JpcHRzL0dVSS9TaG93LUFwcGx5TW9kYWwucHMxUEsBAhQDFAAAAAgAAACcXUPwZdsSBwAAUBUAABsAAAAAAAAAAAAAAKQBk1YGAFNjcmlwdHMvR1VJL1Nob3ctQnViYmxlLnBzMVBLAQIUAxQAAAAIAAAAnF0e07yo4RUAAEBmAAAtAAAAAAAAAAAAAACkAd5dBgBT
#Y3JpcHRzL0dVSS9TaG93LUltcG9ydEV4cG9ydENvbmZpZ1dpbmRvdy5wczFQSwECFAMUAAAACAAAAJxdTv4NX98iAACGswAAHwAAAAAAAAAAAAAApAEKdAYAU2NyaXB0cy9HVUkvU2hvdy1NYWluV2luZG93LnBzMVBLAQIUAxQAAAAIAAAAnF1ARjim1wgAAMghAAAfAAAAAAAAAAAAAACkASaXBgBTY3JpcHRzL0dVSS9TaG93LU1lc3NhZ2VCb3gucHMxUEsBAhQDFAAAAAgAAACcXeS5y5M/EAAAIU8AACgAAAAAAAAAAAAAAKQBOqAGAFNjcmlwdHMvR1VJL1Nob3ct
#UmVzdG9yZUJhY2t1cERpYWxvZy5wczFQSwECFAMUAAAACAAAAJxdO5suWPwGAABjGgAAKAAAAAAAAAAAAAAApAG/sAYAU2NyaXB0cy9HVUkvU2hvdy1SZXN0b3JlQmFja3VwV2luZG93LnBzMVBLAQIUAxQAAAAIAAAAnF12iZhVeQYAAHkSAAAjAAAAAAAAAAAAAACkAQG4BgBTY3JpcHRzL0dVSS9TaG93LVNldHRpbmdzRGlhbG9nLnBzMVBLAQIUAxQAAAAIAAAAnF2rV1j+rgYAAPAUAAAeAAAAAAAAAAAAAACkAbu+BgBTY3JpcHRzL0dVSS9VaS1QcmVmZXJlbmNl
#cy5wczFQSwECFAMUAAAACAAAAJxdx0PlUdwAAACoAQAAIQAAAAAAAAAAAAAApAGlxQYAU2NyaXB0cy9IZWxwZXJzL0FkZC1QYXJhbWV0ZXIucHMxUEsBAhQDFAAAAAgAAACcXVMmAQV/BwAAeh4AACkAAAAAAAAAAAAAAKQBwMYGAFNjcmlwdHMvSGVscGVycy9BcHBseS1SZWdpc3RyeVJlZ0ZpbGUucHMxUEsBAhQDFAAAAAgAAACcXctZzR11AQAAAgQAACwAAAAAAAAAAAAAAKQBhs4GAFNjcmlwdHMvSGVscGVycy9Db25maXJtLVVuc2FmZUFwcFJlbW92YWwucHMx
#UEsBAhQDFAAAAAgAAACcXXnLfpY6AQAAmAIAACUAAAAAAAAAAAAAAKQBRdAGAFNjcmlwdHMvSGVscGVycy9HZW5lcmF0ZS1BcHBzTGlzdC5wczFQSwECFAMUAAAACAAAAJxdnLS1zHIBAAAhBQAANAAAAAAAAAAAAAAApAHC0QYAU2NyaXB0cy9IZWxwZXJzL0dldC1GcmllbmRseVJlZ2lzdHJ5QmFja3VwVGFyZ2V0LnBzMVBLAQIUAxQAAAAIAAAAnF2OoC43xQAAAFYBAAAuAAAAAAAAAAAAAACkAYbTBgBTY3JpcHRzL0hlbHBlcnMvR2V0LUZyaWVuZGx5VGFyZ2V0
#VXNlck5hbWUucHMxUEsBAhQDFAAAAAgAAACcXc9cJErjAQAABwQAACsAAAAAAAAAAAAAAKQBl9QGAFNjcmlwdHMvSGVscGVycy9HZXQtUmVib290RmVhdHVyZUxhYmVscy5wczFQSwECFAMUAAAACAAAAJxdGEpDuZcGAAA9FwAAKQAAAAAAAAAAAAAApAHD1gYAU2NyaXB0cy9IZWxwZXJzL0dldC1SZWdGaWxlT3BlcmF0aW9ucy5wczFQSwECFAMUAAAACAAAAJxduowTHy0BAAAUAgAAKQAAAAAAAAAAAAAApAGh3QYAU2NyaXB0cy9IZWxwZXJzL0dldC1UYXJnZXRQ
#cm9maWxlTmFtZS5wczFQSwECFAMUAAAACAAAAJxdmb6s3QsBAAAGAgAALwAAAAAAAAAAAAAApAEV3wYAU2NyaXB0cy9IZWxwZXJzL0dldC1UYXJnZXRVc2VyRm9yQXBwUmVtb3ZhbC5wczFQSwECFAMUAAAACAAAAJxdz6iqNx4DAACLBwAALgAAAAAAAAAAAAAApAFt4AYAU2NyaXB0cy9IZWxwZXJzL0dldC1Ud2Vha0FwcFJlbW92YWxTdW1tYXJ5LnBzMVBLAQIUAxQAAAAIAAAAnF1T5YobywIAAPwHAAAlAAAAAAAAAAAAAACkAdfjBgBTY3JpcHRzL0hlbHBlcnMv
#R2V0LVVzZXJEaXJlY3RvcnkucHMxUEsBAhQDFAAAAAgAAACcXZvTbi+rAAAA+wAAACAAAAAAAAAAAAAAAKQB5eYGAFNjcmlwdHMvSGVscGVycy9HZXQtVXNlck5hbWUucHMxUEsBAhQDFAAAAAgAAACcXSQi8uvtCQAArSEAACkAAAAAAAAAAAAAAKQBzucGAFNjcmlwdHMvSGVscGVycy9JbXBvcnQtQ29uZmlnVG9QYXJhbXMucHMxUEsBAhQDFAAAAAgAAACcXV3xPohqCAAAghkAACgAAAAAAAAAAAAAAKQBAvIGAFNjcmlwdHMvSGVscGVycy9SZWdpc3RyeS1QYXRo
#SGVscGVycy5wczFQSwECFAMUAAAACAAAAJxdOiDeu+YBAACkAwAAMAAAAAAAAAAAAAAApAGy+gYAU2NyaXB0cy9IZWxwZXJzL1JlbW92ZS1GYWxzZVN3aXRjaFBhcmFtZXRlcnMucHMxUEsBAhQDFAAAAAgAAACcXQWx0yfzHAAAknYAACsAAAAAAAAAAAAAAKQB5vwGAFNjcmlwdHMvSGVscGVycy9SZXNvbHZlLVVzZXJQcm9maWxlUGF0aC5wczFQSwECFAMUAAAACAAAAJxd6aGnDhsFAACuEQAAKgAAAAAAAAAAAAAApAEiGgcAU2NyaXB0cy9IZWxwZXJzL1Rlc3Qt
#Q29uZmlnQ29uc2lzdGVuY3kucHMxUEsBAhQDFAAAAAgAAACcXT74xO8rAQAAagIAAC0AAAAAAAAAAAAAAKQBhR8HAFNjcmlwdHMvSGVscGVycy9UZXN0LU1vZGVyblN0YW5kYnlTdXBwb3J0LnBzMVBLAQIUAxQAAAAIAAAAnF3AKLtVkAMAAIMJAAAuAAAAAAAAAAAAAACkAfsgBwBTY3JpcHRzL0hlbHBlcnMvVGVzdC1Qcm9maWxlUGF0aFJlZGlyZWN0ZWQucHMxUEsBAhQDFAAAAAgAAACcXSZQaNq7AgAAUQgAACcAAAAAAAAAAAAAAKQB1yQHAFNjcmlwdHMvSGVs
#cGVycy9UZXN0LVRhcmdldFVzZXJOYW1lLnBzMVBLAQIUAxQAAAAIAAAAnF2LG+U3agIAAFIFAAAqAAAAAAAAAAAAAACkAdcnBwBTY3JpcHRzL0hlbHBlcnMvVGVzdC1Vc2VyUHJvZmlsZUV4aXN0cy5wczFQSwECFAMUAAAACAAAAJxdDPnK4WoHAAAXGwAAJAAAAAAAAAAAAAAApAGJKgcAU2NyaXB0cy9IZWxwZXJzL1VzZXItSGl2ZUhlbHBlcnMucHMxUEsBAhQDFAAAAAgAAACcXZXQhTQrAgAAtgQAACgAAAAAAAAAAAAAAKQBNTIHAFNjcmlwdHMvSGVscGVycy9X
#aW5kb3dzLUJ1aWxkSGVscGVycy5wczFQSwECFAMUAAAACAAAAJxduAFufVQBAADNAgAAJQAAAAAAAAAAAAAApAGmNAcAU2NyaXB0cy9UaHJlYWRpbmcvSW52b2tlLURvRXZlbnRzLnBzMVBLAQIUAxQAAAAIAAAAnF2bGL/UpwMAAAEJAAAoAAAAAAAAAAAAAACkAT02BwBTY3JpcHRzL1RocmVhZGluZy9JbnZva2UtTm9uQmxvY2tpbmcucHMxUEsBAhQDFAAAAAgAAACcXQhdjmQiJQAAjJEAABAAAAAAAAAAAAAAAKQBKjoHAFdpbjExRGVibG9hdC5wczFQSwUGAAAA
#AIIBggEmggAAel8HAAAA
