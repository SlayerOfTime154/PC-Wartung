#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PC Maintenance for Linux: modular maintenance with a menu, in English or German.
PC Maintenance für Linux: modulare Wartung mit Menü, auf Englisch oder Deutsch.

Companion to the Windows version (Wartung.ps1) in the same repository. Same ideas, Linux tools.
Needs only Python 3.6+ (standard library). Package systems: apt (Debian, Ubuntu, Mint, Pop!_OS), dnf (Fedora,
RHEL, Alma, Rocky), zypper (openSUSE, SLES), pacman (Arch, Manjaro, EndeavourOS), apk (Alpine), xbps (Void),
eopkg (Solus), rpm-ostree (Fedora Silverblue/Kinoite/Bazzite), transactional-update (openSUSE MicroOS/Aeon),
SteamOS 3 (Steam Deck, Steam Machine or a PC; system updates through steamos-update).
NixOS and Gentoo are detected; there the program shows the update commands instead of running them.
Works with and without systemd (cron instead of a timer, dmesg instead of the journal) and with sudo or doas.
Optional tools are used when installed: flatpak, snap, fwupdmgr, smartctl, timeshift, snapper,
dmidecode, lspci, ufw, firewall-cmd, mokutil, memtester, clamscan, debsums.

Start:  sh start-pc-maintenance.sh            (menu)
        sh start-pc-maintenance.sh --dry-run  (check only, change nothing)
        sh start-pc-maintenance.sh --help     (all options)

Data (settings, logs, history): ~/.local/share/pc-maintenance
Reports: ~/Documents/PC-Maintenance-Reports (next to the script when it runs from a USB stick)

Texts: every text is written as t('Deutsch', 'English').
New module: write a function mod_<name>() and add one line to MODULES.
"""

import argparse
import datetime as dt
import glob
import html
import json
import os
import platform
import pwd
import re
import shlex
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile

VERSION = '2026-12-17.4'   # date.number; the self-update compares it with the version on GitHub
REPO_RAW = 'https://raw.githubusercontent.com/SlayerOfTime154/PC-Wartung/main/'
LANG = 'en'


def t(de, en):
    return de if LANG == 'de' else en


class S:
    """Global state of one program run."""
    args = None
    cfg = {}
    log = None
    log_path = None
    notes = 0
    reboot = False
    last_out = []
    results = []
    user = None
    home = ''
    data = ''
    color = False
    hist_before = None
    hist_now = None


# ---------------------------------------------------------------
# Output
# ---------------------------------------------------------------
def _w(text, color=None):
    if S.color and color:
        print('\033[{0}m{1}\033[0m'.format(color, text))
    else:
        print(text)
    sys.stdout.flush()
    if S.log:
        try:
            S.log.write(text + '\n')
            S.log.flush()
        except OSError:
            pass


def step(x): _w(''); _w('=== {0} ==='.format(x), '36')
def sub(x): _w('  -- {0}'.format(x), '36')
def info(x): _w('  [..] {0}'.format(x))
def ok(x): _w('  [OK] {0}'.format(x), '32')


def note(x):
    S.notes += 1
    _w('  [!!] {0}'.format(x), '33')


def num(x, d=1):
    """Number with thousands separator in the style of the current language."""
    s = '{0:,.{1}f}'.format(x, d)
    if LANG == 'de':
        s = s.replace(',', '#').replace('.', ',').replace('#', '.')
    return s


def table(rows, cols, indent='    '):
    """rows: list of items; cols: list of (header, function(item))."""
    rows = list(rows)
    if not rows:
        return
    data = [[str(h) for h, _ in cols]]
    for r in rows:
        line = []
        for _, f in cols:
            try:
                v = f(r)
            except Exception:
                v = None
            line.append('' if v is None else str(v))
        data.append(line)
    widths = [max(len(row[i]) for row in data) for i in range(len(cols))]
    _w('')
    for n, row in enumerate(data):
        _w(indent + '  '.join(c.ljust(widths[i]) for i, c in enumerate(row)).rstrip())
        if n == 0:
            _w(indent + '  '.join('-' * w for w in widths))
    _w('')


def ask(question):
    if S.args.unattended:
        return False
    try:
        a = input('{0} {1} '.format(question, t('(j/N)', '(y/N)')))
    except EOFError:
        return False
    if S.log:
        S.log.write('{0} -> {1}\n'.format(question, a))
    return a.strip().lower() in ('j', 'ja', 'y', 'yes')


def prompt(text):
    try:
        a = input(text + ' ')
    except EOFError:
        a = ''
    if S.log:
        S.log.write('{0} -> {1}\n'.format(text, a))
    return a


# ---------------------------------------------------------------
# Running commands
# ---------------------------------------------------------------
def which(cmd):
    return shutil.which(cmd)


def run(cmd, env=None, timeout=None, show=False, indent='     ', errors=True):
    """Run a command and capture its output. Returns (exit code, text). 127 = not found, 124 = timeout.
    errors=False drops error output, for commands whose list output is parsed."""
    try:
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT if errors else subprocess.DEVNULL, env=env, timeout=timeout,
                           universal_newlines=True, encoding='utf-8', errors='replace')
    except FileNotFoundError:
        return 127, ''
    except subprocess.TimeoutExpired:
        return 124, ''
    except OSError as e:
        return 126, str(e)
    if show:
        for line in p.stdout.splitlines():
            _w(indent + line)
    return p.returncode, p.stdout


def stream(cmd, env=None):
    """Run a command and show (and log) its output live. Returns the exit code."""
    info('$ ' + ' '.join(shlex.quote(c) for c in cmd))
    try:
        p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                             universal_newlines=True, encoding='utf-8', errors='replace', bufsize=1)
    except (FileNotFoundError, OSError) as e:
        note(t('Befehl nicht startbar: {0}', 'Command could not be started: {0}').format(e))
        return 127
    S.last_out = []
    for line in p.stdout:
        S.last_out.append(line)
        _w('     ' + line.rstrip('\n'))
    return p.wait()


SOURCE_ERR = re.compile(r'Could not resolve|Failed to fetch|Failed to retrieve|Temporary failure in name resolution|'
                        r'Curl error|failed to retrieve|Connection refused|Network is unreachable|could not fetch', re.I)


def refresh(cmd, env=None):
    """Refresh the package sources and say so if that failed (many tools return 0 even then)."""
    rc = stream(cmd, env=env)
    if rc != 0 or any(SOURCE_ERR.search(l) for l in S.last_out):
        note(t('Paketquellen konnten nicht (alle) geladen werden. Internetverbindung und Paketquellen prüfen.',
               'Package sources could not (all) be loaded. Check the internet connection and the package sources.'))
    return rc


def attached(cmd):
    """Run a command directly in the terminal (for programs that ask questions themselves). Not logged."""
    info('$ ' + ' '.join(shlex.quote(c) for c in cmd))
    try:
        return subprocess.call(cmd)
    except (FileNotFoundError, OSError) as e:
        note(t('Befehl nicht startbar: {0}', 'Command could not be started: {0}').format(e))
        return 127


def as_user(cmd):
    """Prefix a command so that it runs as the real (not root) user."""
    if os.geteuid() == 0 and S.user.pw_uid != 0:
        if which('sudo'):
            return ['sudo', '-u', S.user.pw_name, '-H', '--'] + cmd
        if which('runuser'):
            return ['runuser', '-u', S.user.pw_name, '--'] + cmd
    return cmd


def read(path, default=''):
    try:
        with open(path, encoding='utf-8', errors='replace') as f:
            return f.read()
    except OSError:
        return default


def apt_env():
    e = dict(os.environ)
    e['DEBIAN_FRONTEND'] = 'noninteractive'
    return e


# ---------------------------------------------------------------
# User, paths, files
# ---------------------------------------------------------------
def find_user():
    name = os.environ.get('PCM_USER') or os.environ.get('SUDO_USER')
    if not name and os.environ.get('PKEXEC_UID'):
        try:
            name = pwd.getpwuid(int(os.environ['PKEXEC_UID'])).pw_name
        except (KeyError, ValueError):
            name = None
    try:
        return pwd.getpwnam(name) if name else pwd.getpwuid(os.getuid())
    except KeyError:
        return pwd.getpwuid(os.getuid())


def xdg_dir(home, key, names):
    for line in read(os.path.join(home, '.config', 'user-dirs.dirs')).splitlines():
        m = re.match(r'\s*XDG_' + key + r'_DIR="(.*)"', line)
        if m:
            p = m.group(1).replace('$HOME', home)
            if os.path.isdir(p):
                return p
    for n in names:
        p = os.path.join(home, n)
        if os.path.isdir(p):
            return p
    return None


def documents_dir(home):
    return xdg_dir(home, 'DOCUMENTS', ('Documents', 'Dokumente')) or home


def own(path):
    """Files in the user's home belong to the user, not to root."""
    if os.geteuid() == 0 and S.user and S.user.pw_uid != 0:
        try:
            os.chown(path, S.user.pw_uid, S.user.pw_gid)
        except OSError:
            pass


def make_dir(path):
    missing = []
    p = os.path.abspath(path)
    while p and not os.path.exists(p):
        missing.append(p)
        p = os.path.dirname(p)
    os.makedirs(path, exist_ok=True)
    for m in missing:
        own(m)


def write_text(path, text):
    make_dir(os.path.dirname(path))
    with open(path, 'w', encoding='utf-8') as f:
        f.write(text)
    own(path)


def dir_size(path, xdev=True):
    """Size on disk in bytes. Does not follow symlinks; stays on one file system."""
    total = 0
    try:
        dev = os.lstat(path).st_dev
    except OSError:
        return 0
    stack = [path]
    while stack:
        d = stack.pop()
        try:
            with os.scandir(d) as it:
                for e in it:
                    try:
                        st = e.stat(follow_symlinks=False)
                    except OSError:
                        continue
                    if e.is_dir(follow_symlinks=False):
                        if not xdev or st.st_dev == dev:
                            stack.append(e.path)
                    else:
                        total += st.st_blocks * 512
        except OSError:
            continue
    return total


def clear_dir(path):
    """Delete the contents of a folder, keep the folder itself."""
    try:
        entries = list(os.scandir(path))
    except OSError:
        return
    for e in entries:
        try:
            if e.is_dir(follow_symlinks=False):
                shutil.rmtree(e.path, ignore_errors=True)
            else:
                os.unlink(e.path)
        except OSError:
            pass


def free_bytes(path='/'):
    try:
        st = os.statvfs(path)
        return st.f_bavail * st.f_frsize
    except OSError:
        return 0


def report_dir():
    if S.args.report_dir:
        return S.args.report_dir
    if S.cfg.get('report_dir'):
        return S.cfg['report_dir']
    here = os.path.dirname(os.path.abspath(__file__))
    if here.startswith(('/media/', '/run/media/', '/mnt/')):   # running from a USB stick: reports go onto the stick
        return os.path.join(here, 'PC-Maintenance-Reports')
    return os.path.join(documents_dir(S.home), 'PC-Maintenance-Reports')


def cfg_path(): return os.path.join(S.data, 'settings.json')
def hist_path(): return os.path.join(S.data, 'history.json')
def log_dir(): return os.path.join(S.data, 'logs')


# ---------------------------------------------------------------
# Settings and language
# ---------------------------------------------------------------
def system_lang():
    for v in ('LC_ALL', 'LC_MESSAGES', 'LANG', 'LANGUAGE'):
        x = os.environ.get(v)
        if x:
            return 'de' if x.lower().startswith('de') else 'en'
    return 'en'


def load_cfg():
    c = {'language': None, 'log_days': 30, 'report_dir': None, 'last_run': None, 'last_modules': None, 'info_shown': False}
    p = cfg_path()
    if not os.path.exists(p):
        return c
    try:
        with open(p, encoding='utf-8') as f:
            j = json.load(f)
        for k in c:
            if k in j:
                c[k] = j[k]
        if c['language'] not in ('de', 'en'):
            c['language'] = None
        if not isinstance(c['log_days'], int) or c['log_days'] < 1:
            c['log_days'] = 30
    except (OSError, ValueError):
        try:
            shutil.copy(p, p + '.broken')
        except OSError:
            pass
        S.cfg_broken = True
    return c


def save_cfg():
    try:
        write_text(cfg_path(), json.dumps(S.cfg, indent=2, ensure_ascii=False))
        return True
    except OSError:
        return False


def last_run_text():
    if not S.cfg.get('last_run'):
        return t('noch nie', 'never')
    try:
        d = (dt.datetime.now() - dt.datetime.strptime(S.cfg['last_run'], '%Y-%m-%d %H:%M')).total_seconds() / 86400
    except ValueError:
        return t('unbekannt', 'unknown')
    when = t('heute', 'today') if d < 1 else t('gestern', 'yesterday') if d < 2 else t('vor {0:.0f} Tagen', '{0:.0f} days ago').format(d)
    return '{0} ({1})'.format(when, S.cfg.get('last_modules'))


def prune_logs(quiet=False):
    removed, freed = 0, 0
    limit = time.time() - 86400 * int(S.cfg.get('log_days') or 30)
    logs = sorted(glob.glob(os.path.join(log_dir(), 'pc-maintenance_*.log')), key=lambda p: os.path.getmtime(p), reverse=True)
    for p in logs[3:]:   # the 3 newest logs always stay
        try:
            if os.path.getmtime(p) < limit:
                freed += os.path.getsize(p)
                os.unlink(p)
                removed += 1
        except OSError:
            pass
    if removed:
        info(t('Archiv-Pflege: {0} alte Logs gelöscht ({1} MB frei).', 'Archive: {0} old logs deleted ({1} MB freed).').format(removed, num(freed / 2**20)))
    elif not quiet:
        info(t('Archiv-Pflege: nichts Altes zu löschen.', 'Archive: nothing old to delete.'))


# ---------------------------------------------------------------
# System information helpers
# ---------------------------------------------------------------
def os_release():
    d = {}
    for line in read('/etc/os-release').splitlines():
        if '=' in line:
            k, v = line.split('=', 1)
            d[k] = v.strip().strip('"')
    return d


def os_name():
    return os_release().get('PRETTY_NAME') or platform.system()


def root_readonly():
    for line in read('/proc/mounts').splitlines():
        parts = line.split()
        if len(parts) > 3 and parts[1] == '/':
            return 'ro' in parts[3].split(',')
    return False


def is_steamos():
    r = os_release()
    return r.get('ID') == 'steamos' or (bool(which('steamos-update')) and 'arch' in r.get('ID_LIKE', ''))


def pkg_manager():
    if is_steamos():
        return 'steamos'         # read-only system image (A/B), updated as a whole by steamos-update
    if os.path.exists('/run/ostree-booted') and which('rpm-ostree'):
        return 'ostree'          # Fedora Silverblue/Kinoite/Bazzite: system image, changes after restart
    if which('transactional-update') and root_readonly():
        return 'transactional'   # openSUSE MicroOS/Aeon/Kalpa
    if os.path.exists('/etc/NIXOS'):
        return 'nix'
    if which('apt-get') and which('dpkg'):
        return 'apt'
    if which('dnf') or which('dnf5') or which('yum'):
        return 'dnf'
    if which('zypper'):
        return 'zypper'
    if which('pacman'):
        return 'pacman'
    if which('apk'):
        return 'apk'
    if which('xbps-install'):
        return 'xbps'
    if which('eopkg'):
        return 'eopkg'
    if which('emerge'):
        return 'portage'
    return None


NO_PM = ('Kein unterstütztes Paketsystem gefunden (apt, dnf, zypper, pacman, apk, xbps, eopkg, rpm-ostree, SteamOS).',
         'No supported package system found (apt, dnf, zypper, pacman, apk, xbps, eopkg, rpm-ostree, SteamOS).')

STEAMOS_RO = ('SteamOS: Das System ist ein schreibgeschütztes Abbild und wird nur als Ganzes von Valve aktualisiert. '
              'Programme am besten als Flatpak installieren (Discover), nicht mit pacman, sonst sind sie nach dem nächsten Update weg.',
              'SteamOS: the system is a read-only image that Valve updates as a whole. '
              'Install programs as Flatpak (Discover), not with pacman, otherwise they are gone after the next update.')


def show_list(names, limit=60):
    info(t('{0} Pakete können aktualisiert werden.', '{0} packages can be updated.').format(len(names)))
    if names:
        _w('     ' + ', '.join(names[:limit]) + (' ...' if len(names) > limit else ''))


def dnf_cmd():
    return 'dnf' if which('dnf') else ('dnf5' if which('dnf5') else 'yum')


def uptime_days():
    try:
        return float(read('/proc/uptime', '0').split()[0]) / 86400
    except (ValueError, IndexError):
        return 0.0


def meminfo():
    m = {}
    for line in read('/proc/meminfo').splitlines():
        parts = line.split()
        if len(parts) >= 2:
            try:
                m[parts[0].rstrip(':')] = int(parts[1]) * 1024
            except ValueError:
                pass
    return m


FS_REAL = {'ext2', 'ext3', 'ext4', 'xfs', 'btrfs', 'f2fs', 'jfs', 'reiserfs', 'zfs', 'vfat', 'exfat', 'ntfs', 'ntfs3', 'fuseblk', 'bcachefs'}


def drives():
    seen, res = set(), []
    for line in read('/proc/mounts').splitlines():
        parts = line.split()
        if len(parts) < 3:
            continue
        dev, mnt, fs = parts[0], parts[1].replace('\\040', ' '), parts[2]
        if len(parts) > 3 and 'ro' in parts[3].split(','):
            continue   # read-only (e.g. recovery or system images): nothing to maintain there
        if fs not in FS_REAL or mnt.startswith('/snap') or dev in seen:
            continue
        seen.add(dev)
        try:
            st = os.statvfs(mnt)
        except OSError:
            continue
        total = st.f_blocks * st.f_frsize
        free = st.f_bavail * st.f_frsize
        if total <= 0:
            continue
        res.append({'Laufwerk': mnt, 'Geraet': dev, 'Dateisystem': fs, 'GesamtGB': round(total / 2**30, 1),
                    'FreiGB': round(free / 2**30, 1), 'FreiProzent': round(100.0 * free / total, 1)})
    return res


def disks(smart=True):
    rc, out = run(['lsblk', '-d', '-J', '-b', '-o', 'NAME,TYPE,MODEL,SIZE,ROTA,TRAN'])
    try:
        devs = [d for d in json.loads(out).get('blockdevices', [])
                if d.get('type') == 'disk' and not str(d.get('name')).startswith(('loop', 'zram', 'ram')) and int(d.get('size') or 0) > 0]
    except (ValueError, AttributeError):
        return []
    res = []
    for d in devs:
        rota = d.get('rota') in (True, '1', 1)
        item = {'Name': d.get('name'), 'Modell': (d.get('model') or '').strip(), 'GB': round(int(d.get('size') or 0) / 1e9),
                'Typ': 'HDD' if rota else 'SSD', 'Anschluss': d.get('tran') or '', 'Zustand': None, 'TempC': None, 'VerschleissProzent': None}
        if smart and which('smartctl'):
            rc, o = run(['smartctl', '-j', '-H', '-A', '/dev/' + d['name']], timeout=60)
            try:
                j = json.loads(o)
                passed = j.get('smart_status', {}).get('passed')
                item['Zustand'] = 'OK' if passed is True else ('FAILED' if passed is False else None)
                item['TempC'] = j.get('temperature', {}).get('current')
                item['VerschleissProzent'] = j.get('nvme_smart_health_information_log', {}).get('percentage_used')
                item['Betriebsstunden'] = j.get('power_on_time', {}).get('hours')
            except ValueError:
                pass
        res.append(item)
    return res


def reboot_required():
    if os.path.exists('/var/run/reboot-required'):
        return True
    if which('needs-restarting'):
        rc, _ = run(['needs-restarting', '-r'], timeout=120)
        if rc == 1:
            return True
    rel = platform.release()
    if rel and os.path.isdir('/lib/modules') and os.listdir('/lib/modules') and not os.path.isdir(os.path.join('/lib/modules', rel)):
        return True   # e.g. Arch: running kernel's modules were replaced by an update
    return False


PKG_RE = re.compile(r'^[A-Za-z0-9@_+][A-Za-z0-9@._+-]*$')
UNIT_RE = re.compile(r'^[\w@\-.:\\]+\.(service|socket|mount|automount|timer|target|path|scope|slice|swap|device)$')


def failed_units():
    if not systemd_running():
        return []
    rc, out = run(['systemctl', '--failed', '--no-legend', '--plain'], timeout=30)
    res = []
    for line in out.splitlines():
        for tok in line.split():
            if UNIT_RE.match(tok):
                res.append(tok)
                break
    return res


def systemd_running():
    rc, out = run(['systemctl', 'is-system-running'], timeout=15)
    return out.strip() not in ('', 'offline', 'unknown')


# ---------------------------------------------------------------
# Status (warnings) and HTML/JSON report
# ---------------------------------------------------------------
def get_status():
    w = []
    up = uptime_days()
    if up > 14:
        w.append(t('Seit {0:.0f} Tagen kein Neustart (Kernel-Updates werden erst danach aktiv).',
                   'No restart for {0:.0f} days (kernel updates only take effect after one).').format(up))
    dr = drives()
    for d in dr:
        if d['FreiProzent'] < 15 and d['FreiGB'] < 20:
            w.append(t('Laufwerk {0} fast voll: {1} GB frei ({2} %).', 'Drive {0} almost full: {1} GB free ({2} %).').format(d['Laufwerk'], num(d['FreiGB']), num(d['FreiProzent'])))
    ds = disks()
    for d in ds:
        if d['Zustand'] == 'FAILED':
            w.append(t('Datenträger {0}: SMART meldet einen Fehler. Backup machen!', 'Disk {0}: SMART reports a failure. Make a backup!').format(d['Name']))
        if d['TempC'] and d['TempC'] > 60:
            w.append(t('Datenträger {0} ist heiß: {1} °C.', 'Disk {0} is hot: {1} °C.').format(d['Name'], d['TempC']))
        if d['VerschleissProzent'] and d['VerschleissProzent'] > 80:
            w.append(t('Datenträger {0}: Verschleiß {1} %.', 'Disk {0}: wear {1} %.').format(d['Name'], d['VerschleissProzent']))
    if reboot_required():
        w.append(t('Ein Neustart ist nötig, um Updates abzuschließen.', 'A restart is needed to finish updates.'))
    fu = failed_units()
    if fu:
        w.append(t('{0} fehlgeschlagene Systemdienste: {1}', '{0} failed system services: {1}').format(len(fu), ', '.join(fu[:8])))
    try:
        if S.cfg.get('last_run') and (dt.datetime.now() - dt.datetime.strptime(S.cfg['last_run'], '%Y-%m-%d %H:%M')).days > 45:
            w.append(t('Die letzte Wartung ist über 45 Tage her.', 'The last maintenance was more than 45 days ago.'))
    except ValueError:
        pass
    return {'Computer': socket.gethostname(), 'Zeit': dt.datetime.now().strftime('%Y-%m-%d %H:%M'),
            'System': '{0}, Kernel {1}'.format(os_name(), platform.release()), 'UptimeTage': round(up, 1),
            'Laufwerke': dr, 'Platten': ds, 'Warnungen': w}


def show_status(s):
    info(t('{0}: {1}, letzter Neustart vor {2} Tagen', '{0}: {1}, last restart {2} days ago').format(s['Computer'], s['System'], num(s['UptimeTage'])))
    table(s['Laufwerke'], [(t('Laufwerk', 'Drive'), lambda d: d['Laufwerk']), (t('Gerät', 'Device'), lambda d: d['Geraet']),
                           (t('Gesamt GB', 'Total GB'), lambda d: num(d['GesamtGB'])), (t('Frei GB', 'Free GB'), lambda d: num(d['FreiGB'])),
                           (t('Frei %', 'Free %'), lambda d: num(d['FreiProzent']))])
    if s['Platten']:
        table(s['Platten'], [(t('Name', 'Name'), lambda d: d['Name']), (t('Modell', 'Model'), lambda d: d['Modell']),
                             (t('Typ', 'Type'), lambda d: d['Typ']), (t('Zustand', 'Health'), lambda d: d['Zustand'] or '?'),
                             (t('Temp. °C', 'Temp. °C'), lambda d: d['TempC']), (t('Verschleiß %', 'Wear %'), lambda d: d['VerschleissProzent'])])
        if not which('smartctl'):
            info(t('Für Zustand und Temperatur der Datenträger das Paket "smartmontools" installieren.',
                   'Install the package "smartmontools" to see disk health and temperature.'))
    if not s['Warnungen']:
        ok(t('Keine Warnungen.', 'No warnings.'))
    for x in s['Warnungen']:
        note(x)


def write_report(s):
    folder = report_dir()
    make_dir(folder)
    base = os.path.join(folder, '{0}_{1}'.format(s['Computer'], dt.date.today().isoformat()))
    if s['Computer'] == socket.gethostname():
        s['Sicherheit'] = security_rows()
        s['Verlauf'] = [h for h in load_history() if h.get('Computer') == s['Computer']][-10:]
    write_text(base + '.json', json.dumps(s, indent=2, ensure_ascii=False))
    e = html.escape
    h = ["<!DOCTYPE html><html lang='{0}'><head><meta charset='utf-8'><title>PC Maintenance {1}</title>"
         "<style>body{{font-family:sans-serif;margin:2em}}table{{border-collapse:collapse;margin-bottom:1em}}"
         "td,th{{border:1px solid #bbb;padding:4px 10px;text-align:left}}.w{{color:#b00}}.ok{{color:#070}}.g{{color:#a60}}.grau{{color:#777}}"
         "</style></head><body>".format(LANG, e(s['Computer']))]
    h.append('<h1>{0}</h1><p>{1}<br>{2}: {3}, {4}</p><h2>{5}</h2>'.format(
        e(s['Computer']), e(s['System']), e(t('Stand', 'As of')), e(s['Zeit']),
        e(t('letzter Neustart vor {0} Tagen', 'last restart {0} days ago').format(num(s['UptimeTage']))), e(t('Warnungen', 'Warnings'))))
    if not s['Warnungen']:
        h.append("<p class='ok'>{0}</p>".format(e(t('Keine Warnungen.', 'No warnings.'))))
    else:
        h.append('<ul>' + ''.join("<li class='w'>{0}</li>".format(e(x)) for x in s['Warnungen']) + '</ul>')

    def tab(title, heads, rows):
        h.append('<h2>{0}</h2><table><tr>{1}</tr>'.format(e(title), ''.join('<th>{0}</th>'.format(e(x)) for x in heads)))
        for r in rows:
            h.append('<tr>' + ''.join(c if c.startswith('<td') else '<td>{0}</td>'.format(e(c)) for c in r) + '</tr>')
        h.append('</table>')

    tab(t('Laufwerke', 'Drives'), [t('Laufwerk', 'Drive'), t('Gesamt GB', 'Total GB'), t('Frei GB', 'Free GB'), t('Frei %', 'Free %')],
        [[d['Laufwerk'], num(d['GesamtGB']), num(d['FreiGB']), num(d['FreiProzent'])] for d in s['Laufwerke']])
    tab(t('Datenträger', 'Disks'), [t('Name', 'Name'), t('Modell', 'Model'), t('Typ', 'Type'), t('Zustand', 'Health'), t('Temp. °C', 'Temp. °C'), t('Verschleiß %', 'Wear %')],
        [[d['Name'], d['Modell'], d['Typ'], d['Zustand'] or '?', str(d['TempC'] or ''), str(d['VerschleissProzent'] or '')] for d in s['Platten']])
    if s.get('Sicherheit'):
        cls = {'Gruen': 'ok', 'Gelb': 'g', 'Rot': 'w', 'Grau': 'grau'}
        tab(t('Sicherheit', 'Security'), [t('Bereich', 'Area'), t('Status', 'Status'), t('Detail', 'Detail')],
            [[z['Bereich'], "<td class='{0}'>{1}</td>".format(cls[z['Ampel']], e(light_word(z['Ampel']))), z['Detail']] for z in s['Sicherheit']])
    if s.get('Verlauf'):
        tab(t('Verlauf (letzte Läufe)', 'History (recent runs)'), [t('Zeit', 'Time'), t('Module', 'Modules'), t('Hinweise', 'Notes'), t('Frei GB', 'Free GB')],
            [[v.get('Zeit', ''), v.get('Module', ''), str(v.get('Hinweise', '')), ', '.join('{0} {1}'.format(l['Laufwerk'], l['FreiGB']) for l in v.get('Laufwerke', []))]
             for v in s['Verlauf']])
    h.append('</body></html>')
    write_text(base + '.html', '\n'.join(h))
    return base


# ---------------------------------------------------------------
# History
# ---------------------------------------------------------------
def load_history():
    try:
        with open(hist_path(), encoding='utf-8') as f:
            j = json.load(f)
        return j if isinstance(j, list) else []
    except (OSError, ValueError):
        return []


def new_history_entry(modules, notes, failed):
    return {'Zeit': dt.datetime.now().strftime('%Y-%m-%d %H:%M'), 'Computer': socket.gethostname(), 'Module': modules,
            'Hinweise': notes, 'Fehler': failed, 'Laufwerke': [{'Laufwerk': d['Laufwerk'], 'FreiGB': d['FreiGB']} for d in drives()]}


def save_history(entry):
    allh = (load_history() + [entry])[-50:]
    try:
        write_text(hist_path(), json.dumps(allh, indent=2, ensure_ascii=False))
    except OSError as ex:
        note(t('Verlauf nicht gespeichert: {0}', 'History not saved: {0}').format(ex))


def show_comparison():
    j, v = S.hist_now, S.hist_before
    if not j:
        return
    if not v:
        info(t('Verlauf: erster gespeicherter Lauf. Ab dem nächsten Lauf gibt es hier einen Vergleich.',
               'History: first saved run. From the next run on there is a comparison here.'))
        return
    info(t('Vergleich mit dem letzten Lauf ({0}):', 'Compared with the last run ({0}):').format(v.get('Zeit')))
    old = {l['Laufwerk']: l['FreiGB'] for l in v.get('Laufwerke', [])}
    for l in j['Laufwerke']:
        if l['Laufwerk'] in old:
            diff = l['FreiGB'] - old[l['Laufwerk']]
            info(t('  {0} frei: {1} GB (vorher {2} GB, Änderung {3} GB)', '  {0} free: {1} GB (before {2} GB, change {3} GB)').format(
                l['Laufwerk'], num(l['FreiGB']), num(old[l['Laufwerk']]), ('+' if diff > 0 else '') + num(diff)))
        else:
            info(t('  {0} frei: {1} GB (neu)', '  {0} free: {1} GB (new)').format(l['Laufwerk'], num(l['FreiGB'])))
    if v.get('Module') == j['Module']:
        info(t('  Hinweise: {0} (vorher {1}, gleiche Module)', '  Notes: {0} (before {1}, same modules)').format(j['Hinweise'], v.get('Hinweise')))


# ---------------------------------------------------------------
# Security check (read only). Light: Gruen = OK, Gelb = check, Rot = warning, Grau = unknown
# ---------------------------------------------------------------
def light_word(a):
    return {'Gruen': t('OK', 'OK'), 'Gelb': t('prüfen', 'check'), 'Rot': t('WARNUNG', 'WARNING')}.get(a, t('unbekannt', 'unknown'))


def security_rows():
    z = []

    def add(area, light, detail):
        z.append({'Bereich': area, 'Ampel': light, 'Detail': detail})

    fw = t('Firewall', 'Firewall')
    if which('ufw'):
        rc, o = run(['ufw', 'status'])
        if 'Status: active' in o or 'Status: aktiv' in o:
            add(fw, 'Gruen', t('ufw aktiv', 'ufw active'))
        else:
            add(fw, 'Gelb', t('ufw installiert, aber aus (einschalten: sudo ufw enable)', 'ufw installed but off (turn on: sudo ufw enable)'))
    elif which('firewall-cmd'):
        rc, o = run(['firewall-cmd', '--state'])
        add(fw, 'Gruen' if o.strip() == 'running' else 'Gelb', t('firewalld läuft', 'firewalld running') if o.strip() == 'running' else t('firewalld läuft nicht', 'firewalld not running'))
    else:
        rc, o = run(['nft', 'list', 'ruleset']) if which('nft') else (1, '')
        rc2, o2 = run(['iptables', '-S', 'INPUT']) if which('iptables') else (1, '')
        if re.search(r'hook input.*policy drop', o):
            add(fw, 'Gruen', t('nftables-Regeln für eingehende Verbindungen', 'nftables rules for incoming connections'))
        elif re.search(r'^-P INPUT DROP', o2, re.M):
            add(fw, 'Gruen', t('iptables-Regeln für eingehende Verbindungen', 'iptables rules for incoming connections'))
        else:
            add(fw, 'Gelb', t('keine Firewall erkannt', 'no firewall detected'))

    sb = 'Secure Boot'
    if not os.path.isdir('/sys/firmware/efi'):
        add(sb, 'Grau', t('Legacy-BIOS, kein UEFI', 'legacy BIOS, no UEFI'))
    else:
        state = None
        if which('mokutil'):
            rc, o = run(['mokutil', '--sb-state'])
            if 'enabled' in o.lower():
                state = True
            elif 'disabled' in o.lower():
                state = False
        if state is None:
            for p in glob.glob('/sys/firmware/efi/efivars/SecureBoot-*'):
                try:
                    with open(p, 'rb') as f:
                        b = f.read()
                    state = bool(b and b[-1] == 1)
                except OSError:
                    pass
        if state is True:
            add(sb, 'Gruen', t('an', 'on'))
        elif state is False and is_steamos():
            add(sb, 'Grau', t('aus (für SteamOS auf einem PC nötig)', 'off (needed for SteamOS on a PC)'))
        elif state is False:
            add(sb, 'Gelb', t('aus', 'off'))
        else:
            add(sb, 'Grau', t('nicht abfragbar', 'cannot be read'))

    enc = t('Verschlüsselung (/)', 'Encryption (/)')
    rc, src = run(['findmnt', '-n', '-o', 'SOURCE', '/'])
    src = re.sub(r'\[.*\]$', '', src.strip())
    if src.startswith('/dev/'):
        rc, types = run(['lsblk', '-n', '-s', '-o', 'TYPE', src])
        if 'crypt' in types.split():
            add(enc, 'Gruen', t('verschlüsselt (LUKS)', 'encrypted (LUKS)'))
        else:
            add(enc, 'Gelb', t('nicht verschlüsselt (für Laptops empfohlen)', 'not encrypted (recommended for laptops)'))
    else:
        add(enc, 'Grau', t('nicht abfragbar', 'cannot be read'))

    if os.path.exists('/sys/class/tpm/tpm0'):
        add('TPM', 'Gruen', t('vorhanden', 'present'))
    else:
        add('TPM', 'Gelb', t('nicht vorhanden oder im BIOS aus', 'not present or turned off in the BIOS'))

    au = t('Automatische Updates', 'Automatic updates')
    pm = pkg_manager()
    if pm == 'apt':
        conf = ''.join(read(p) for p in glob.glob('/etc/apt/apt.conf.d/*'))
        if re.search(r'Unattended-Upgrade\s+"1"', conf):
            add(au, 'Gruen', t('Sicherheitsupdates automatisch (unattended-upgrades)', 'security updates automatic (unattended-upgrades)'))
        else:
            add(au, 'Gelb', t('aus (Paket unattended-upgrades)', 'off (package unattended-upgrades)'))
    elif pm == 'dnf':
        on = any(run(['systemctl', 'is-enabled', u])[1].strip() == 'enabled' for u in ('dnf-automatic.timer', 'dnf5-automatic.timer', 'dnf-automatic-install.timer'))
        add(au, 'Gruen' if on else 'Gelb', t('dnf-automatic an', 'dnf-automatic on') if on else t('aus (Paket dnf-automatic)', 'off (package dnf-automatic)'))
    elif pm == 'steamos':
        add(au, 'Gruen', t('über Steam (Einstellungen > System)', 'through Steam (Settings > System)'))
        if which('steamos-readonly'):
            ro = run(['steamos-readonly', 'status'])[1]
            add(t('Schreibschutz (SteamOS)', 'Write protection (SteamOS)'), 'Gelb' if 'disabled' in ro else 'Gruen',
                t('aus (sudo steamos-readonly enable)', 'off (sudo steamos-readonly enable)') if 'disabled' in ro else t('an', 'on'))
    elif pm in ('ostree', 'transactional'):
        unit = 'rpm-ostreed-automatic.timer' if pm == 'ostree' else 'transactional-update.timer'
        on = run(['systemctl', 'is-enabled', unit])[1].strip() == 'enabled'
        add(au, 'Gruen' if on else 'Gelb', (t('an ({0})', 'on ({0})') if on else t('aus ({0})', 'off ({0})')).format(unit))
    else:
        add(au, 'Gelb', t('nicht eingerichtet, regelmäßig selbst aktualisieren', 'not set up, update regularly yourself'))

    ssh = t('SSH-Server', 'SSH server')
    sshd = which('sshd') or ('/usr/sbin/sshd' if os.path.exists('/usr/sbin/sshd') else None)
    if not sshd:
        add(ssh, 'Gruen', t('nicht installiert', 'not installed'))
    else:
        active = any(run(['systemctl', 'is-active', u])[1].strip() == 'active' for u in ('ssh', 'sshd', 'ssh.socket'))
        rc, o = run([sshd, '-T'])
        root = re.search(r'^permitrootlogin\s+(\S+)', o, re.M)
        pw = re.search(r'^passwordauthentication\s+(\S+)', o, re.M)
        if not active:
            add(ssh, 'Gruen', t('installiert, aber aus', 'installed but off'))
        elif root and root.group(1) == 'yes':
            add(ssh, 'Rot', t('an, root darf sich mit Passwort anmelden', 'on, root may log in with a password'))
        elif pw and pw.group(1) == 'yes':
            add(ssh, 'Gelb', t('an, Anmeldung mit Passwort erlaubt', 'on, password login allowed'))
        else:
            add(ssh, 'Gruen', t('an, nur mit Schlüssel', 'on, key login only'))

    mac = t('Schutzrahmen (AppArmor/SELinux)', 'Protection (AppArmor/SELinux)')
    if read('/sys/module/apparmor/parameters/enabled').strip() == 'Y':
        add(mac, 'Gruen', t('AppArmor an', 'AppArmor on'))
    elif which('getenforce'):
        mode = run(['getenforce'])[1].strip()
        add(mac, 'Gruen' if mode == 'Enforcing' else 'Gelb', 'SELinux: ' + (mode or '?'))
    else:
        add(mac, 'Gelb', t('weder AppArmor noch SELinux aktiv', 'neither AppArmor nor SELinux active'))
    return z


# ---------------------------------------------------------------
# Modules
# ---------------------------------------------------------------
def skipped():
    info(t('Übersprungen (Nur anzeigen).', 'Skipped (display only).'))


def mod_snapshot():
    if S.args.dry:
        skipped()
        return
    if which('timeshift'):
        rc = stream(['timeshift', '--create', '--comments', 'PC Maintenance', '--tags', 'O'])
        if rc == 0:
            ok(t('Timeshift-Snapshot angelegt.', 'Timeshift snapshot created.'))
        else:
            note(t('Timeshift meldet Code {0} (ist Timeshift eingerichtet?).', 'Timeshift reports code {0} (is Timeshift set up?).').format(rc))
    elif which('snapper'):
        rc, o = run(['snapper', 'create', '--description', 'PC Maintenance', '--cleanup-algorithm', 'number'], show=True)
        if rc == 0:
            ok(t('Snapper-Snapshot angelegt.', 'Snapper snapshot created.'))
        else:
            note(t('Snapper meldet Code {0}.', 'Snapper reports code {0}.').format(rc))
    else:
        info(t('Kein Snapshot-Werkzeug gefunden (Timeshift oder Snapper). Empfehlung: Timeshift installieren, dann lassen sich Änderungen rückgängig machen.',
               'No snapshot tool found (Timeshift or Snapper). Recommended: install Timeshift so changes can be undone.'))


def mod_updates():
    pm = pkg_manager()
    if not pm:
        note(t(*NO_PM))
        return
    info(t('Paketmanager: {0}', 'Package manager: {0}').format(pm))
    if pm == 'steamos':
        info(t('SteamOS-Systemupdate (wie unter Einstellungen > System in Steam). Es wird ins zweite Systemabbild geschrieben und gilt nach dem Neustart.',
               'SteamOS system update (like Settings > System in Steam). It is written to the second system image and applies after a restart.'))
        rc, o = run(['steamos-update', 'check'], timeout=300, show=True)
        if S.args.dry:
            return
        if not ask(t('SteamOS-Update jetzt suchen und installieren?', 'Look for a SteamOS update and install it now?')):
            info(t('Nicht aktualisiert. Alternativ in Steam: Einstellungen > System > Nach Updates suchen.',
                   'Not updated. Alternatively in Steam: Settings > System > Check for updates.'))
            return
        rc = stream(['steamos-update'])
        text = ''.join(S.last_out)
        if rc == 0 and re.search(r'reboot|restart|Neustart', text, re.I):
            S.reboot = True
        info(t('Wurde ein Update installiert, wird es mit dem nächsten Neustart aktiv.', 'If an update was installed, it becomes active with the next restart.'))
        return
    if pm == 'apt':
        refresh(['apt-get', 'update'], env=apt_env())
        rc, o = run(['apt', 'list', '--upgradable'], env=apt_env())
        pakete = [l.split('/')[0] for l in o.splitlines() if '[' in l and '/' in l]
        info(t('{0} Pakete können aktualisiert werden.', '{0} packages can be updated.').format(len(pakete)))
        if pakete:
            _w('     ' + ', '.join(pakete[:60]) + (' ...' if len(pakete) > 60 else ''))
        if S.args.dry or not pakete:
            return
        rc = stream(['apt-get', '-y', '-o', 'Dpkg::Options::=--force-confdef', '-o', 'Dpkg::Options::=--force-confold',
                     'upgrade', '--with-new-pkgs'], env=apt_env())
    elif pm == 'dnf':
        d = dnf_cmd()
        rc, o = run([d, '-q', 'check-update', '--refresh'], timeout=900, errors=False)
        pakete = [l.split()[0] for l in o.splitlines() if rc == 100 and l.strip() and not l.startswith((' ', 'Obsoleting', 'Last metadata')) and len(l.split()) >= 3]
        if rc == 1:
            note(t('{0} check-update meldet einen Fehler.', '{0} check-update reports an error.').format(d))
        info(t('{0} Pakete können aktualisiert werden.', '{0} packages can be updated.').format(len(pakete)))
        if pakete:
            _w('     ' + ', '.join(pakete[:60]) + (' ...' if len(pakete) > 60 else ''))
        if S.args.dry or rc != 100:
            return
        rc = stream([d, '-y', 'upgrade'])
    elif pm == 'zypper':
        refresh(['zypper', '--non-interactive', 'refresh'])
        tumbleweed = 'tumbleweed' in os_release().get('ID', '') or 'Tumbleweed' in os_name()
        rc, o = run(['zypper', '--non-interactive', 'list-updates'] + (['--all'] if not tumbleweed else []), show=True)
        if S.args.dry:
            return
        rc = stream(['zypper', '--non-interactive', 'dup' if tumbleweed else 'update', '--auto-agree-with-licenses'])
    elif pm == 'apk':
        refresh(['apk', 'update'])
        rc, o = run(['apk', 'version', '-l', '<'], timeout=300, errors=False)
        show_list([l.split()[0] for l in o.splitlines() if '<' in l])
        if S.args.dry:
            return
        rc = stream(['apk', 'upgrade'])
    elif pm == 'xbps':
        refresh(['xbps-install', '-S'])
        rc, o = run(['xbps-install', '-Mun'], timeout=300, errors=False)
        show_list([l.split()[0] for l in o.splitlines() if l.strip()])
        if S.args.dry:
            return
        stream(['xbps-install', '-yu', 'xbps'])   # xbps itself first, as Void recommends
        rc = stream(['xbps-install', '-yu'])
    elif pm == 'eopkg':
        rc, o = run(['eopkg', 'lu'], timeout=600, show=True)
        if S.args.dry:
            return
        rc = stream(['eopkg', 'up', '-y'])
    elif pm == 'ostree':
        info(t('Unveränderliches System (rpm-ostree): Das Update wird als neues Systemabbild vorbereitet und gilt nach dem Neustart.',
               'Immutable system (rpm-ostree): the update is prepared as a new system image and applies after a restart.'))
        rc, o = run(['rpm-ostree', 'upgrade', '--check'], timeout=900, show=True)
        if S.args.dry or rc == 77:   # 77 = no update available
            return
        rc = stream(['rpm-ostree', 'upgrade'])
        if rc == 0:
            S.reboot = True
    elif pm == 'transactional':
        info(t('Unveränderliches System (transactional-update): Das Update gilt nach dem Neustart.',
               'Immutable system (transactional-update): the update applies after a restart.'))
        run(['zypper', '--non-interactive', 'list-updates'], timeout=600, show=True)
        if S.args.dry:
            return
        rc = stream(['transactional-update', '--non-interactive', 'dup'])
        if rc == 0:
            S.reboot = True
    elif pm == 'nix':
        run(['nixos-version'], show=True)
        info(t('NixOS wird über seine Konfiguration aktualisiert. Das Programm ändert sie nicht. Befehl: sudo nixos-rebuild switch --upgrade (mit Flakes: nix flake update, dann nixos-rebuild switch).',
               'NixOS is updated through its configuration. This program does not change it. Command: sudo nixos-rebuild switch --upgrade (with flakes: nix flake update, then nixos-rebuild switch).'))
        return
    elif pm == 'portage':
        info(t('Gentoo: Updates werden kompiliert und brauchen Entscheidungen, deshalb nur der Befehl: sudo emerge --sync && sudo emerge -auDN @world',
               'Gentoo: updates are compiled and need decisions, so only the command: sudo emerge --sync && sudo emerge -auDN @world'))
        return
    else:
        if which('checkupdates'):
            rc, o = run(['checkupdates'], timeout=600, show=True)
            info(t('{0} Pakete können aktualisiert werden.', '{0} packages can be updated.').format(len([l for l in o.splitlines() if l.strip()])))
        else:
            info(t('Für eine Vorschau das Paket "pacman-contrib" (checkupdates) installieren.', 'For a preview install the package "pacman-contrib" (checkupdates).'))
        if S.args.dry:
            return
        rc = stream(['pacman', '-Syu', '--noconfirm'])
    if rc == 0:
        ok(t('Systemupdates installiert.', 'System updates installed.'))
    else:
        note(t('Der Paketmanager meldet Code {0}. Details im Protokoll; ggf. Modul "Paketverwaltung reparieren".',
               'The package manager reports code {0}. Details in the log; if needed use the module "Repair package management".').format(rc))
    if reboot_required():
        S.reboot = True


def mod_apps():
    found = False
    if which('flatpak'):
        found = True
        sub('Flatpak')
        run(['flatpak', 'remote-ls', '--updates', '--system'], timeout=300, show=True)
        if not S.args.dry:
            stream(['flatpak', 'update', '-y', '--noninteractive', '--system'])
            if os.path.isdir(os.path.join(S.home, '.local', 'share', 'flatpak')):
                stream(as_user(['flatpak', 'update', '-y', '--noninteractive', '--user']))
    if which('snap'):
        found = True
        sub('Snap')
        run(['snap', 'refresh', '--list'], timeout=300, show=True)
        if not S.args.dry:
            stream(['snap', 'refresh'])
    if not found:
        info(t('Weder Flatpak noch Snap installiert, nichts zu tun.', 'Neither Flatpak nor Snap installed, nothing to do.'))


def mod_firmware():
    if not which('fwupdmgr'):
        info(t('fwupd ist nicht installiert (Paket "fwupd"). Damit lassen sich BIOS-, SSD- und Geräte-Firmware aktualisieren.',
               'fwupd is not installed (package "fwupd"). It updates BIOS, SSD and device firmware.'))
        return
    run(['fwupdmgr', 'refresh'], timeout=300)
    rc, o = run(['fwupdmgr', 'get-updates'], timeout=300, show=True)
    if rc != 0 or 'No updates' in o or 'No updatable' in o:
        ok(t('Keine Firmware-Updates verfügbar.', 'No firmware updates available.'))
        return
    if S.args.dry:
        skipped()
        return
    info(t('Firmware-Updates werden nur nach Rückfrage installiert. Während des Updates den Strom nicht trennen.',
           'Firmware updates are only installed after asking. Do not cut the power during the update.'))
    if ask(t('Firmware-Updates jetzt installieren? (fwupd fragt danach selbst noch einmal)', 'Install firmware updates now? (fwupd will ask again itself)')):
        rc = attached(['fwupdmgr', 'update'])
        if rc not in (0, 2):
            note(t('fwupdmgr meldet Code {0}.', 'fwupdmgr reports code {0}.').format(rc))
        S.reboot = True


def installed_kernels(pm):
    if pm == 'apt':
        rc, o = run(['dpkg-query', '-W', '-f', '${Package} ${Status}\n', 'linux-image-[0-9]*'])
        return [l.split()[0] for l in o.splitlines() if 'install ok installed' in l]
    if pm == 'dnf':
        rc, o = run(['rpm', '-q', 'kernel-core'])
        if rc != 0:
            rc, o = run(['rpm', '-q', 'kernel'])
        return [l for l in o.splitlines() if l.startswith('kernel')]
    if pm == 'zypper':
        rc, o = run(['rpm', '-qa', 'kernel-default*'])
        return [l for l in o.splitlines() if l.strip()]
    if pm == 'pacman':
        rc, o = run(['pacman', '-Q'])
        return [l for l in o.splitlines() if re.match(r'^linux(-lts|-zen|-hardened)?\s', l)]
    if pm == 'xbps':
        rc, o = run(['xbps-query', '-l'])
        return [l.split()[1] for l in o.splitlines() if re.match(r'^ii\s+linux\d', l)]
    if pm == 'apk':
        rc, o = run(['apk', 'info'])
        return [l for l in o.split() if re.match(r'^linux-(lts|virt|edge|rpi)$', l)]
    return []


def mod_packages():
    pm = pkg_manager()
    if not pm:
        note(t(*NO_PM))
        return
    info(t('Laufender Kernel: {0}', 'Running kernel: {0}').format(platform.release()))
    if pm == 'steamos':
        info(t(*STEAMOS_RO))
        return
    k = installed_kernels(pm)
    if k:
        info(t('Installierte Kernel ({0}): {1}', 'Installed kernels ({0}): {1}').format(len(k), ', '.join(k)))
    if pm == 'apt':
        rc, o = run(['apt-get', '-s', '--purge', 'autoremove'], env=apt_env())
        weg = [l.split()[1] for l in o.splitlines() if l.startswith('Purg ') or l.startswith('Remv ')]
        if not weg:
            ok(t('Keine überflüssigen Pakete.', 'No unneeded packages.'))
            return
        info(t('{0} überflüssige Pakete (z. B. alte Kernel): {1}', '{0} unneeded packages (e.g. old kernels): {1}').format(len(weg), ', '.join(weg[:40])))
        if S.args.dry:
            return
        rc = stream(['apt-get', '-y', '--purge', 'autoremove'], env=apt_env())
    elif pm == 'dnf':
        d = dnf_cmd()
        if S.args.dry:
            run([d, 'autoremove', '--assumeno'], timeout=600, show=True)
            info(t('Alte Kernel entfernt dnf selbst (Einstellung installonly_limit).', 'dnf removes old kernels itself (setting installonly_limit).'))
            return
        rc = stream([d, '-y', 'autoremove'])
    elif pm in ('zypper', 'transactional'):
        run(['zypper', '--non-interactive', 'packages', '--unneeded'], timeout=600, show=True)
        info(t('openSUSE: unbenötigte Pakete werden nur angezeigt. Alte Kernel entfernt zypper selbst (purge-kernels).',
               'openSUSE: unneeded packages are only shown. zypper removes old kernels itself (purge-kernels).'))
        return
    elif pm == 'xbps':
        rc, o = run(['xbps-remove', '-on'], errors=False)
        weg = [l.split()[0] for l in o.splitlines() if l.strip() and PKG_RE.match(l.split()[0]) and not l.startswith(('Name', 'Size'))]
        info(t('{0} verwaiste Pakete: {1}', '{0} orphaned packages: {1}').format(len(weg), ', '.join(weg[:40])) if weg else t('Keine verwaisten Pakete.', 'No orphaned packages.'))
        if which('vkpurge'):
            rc, o = run(['vkpurge', 'list'])
            alt = [l for l in o.split() if l]
            if alt:
                info(t('Alte Kernel: {0}', 'Old kernels: {0}').format(', '.join(alt)))
        if S.args.dry or not ask(t('Verwaiste Pakete und alte Kernel entfernen?', 'Remove orphaned packages and old kernels?')):
            return
        rc = stream(['xbps-remove', '-oy']) if weg else 0
        if which('vkpurge'):
            rc = rc or stream(['vkpurge', 'rm', 'all'])
    elif pm == 'eopkg':
        if S.args.dry:
            info(t('Verwaiste Pakete entfernt: eopkg rmo (wird nur ohne --dry-run ausgeführt).', 'Orphaned packages are removed with: eopkg rmo (only without --dry-run).'))
            return
        rc = stream(['eopkg', 'rmo', '-y'])
    elif pm == 'apk':
        info(t('Alpine entfernt nicht mehr benötigte Pakete bei jedem Update selbst, nichts zu tun.', 'Alpine removes packages that are no longer needed itself with every update, nothing to do.'))
        return
    elif pm == 'ostree':
        run(['rpm-ostree', 'status'], show=True)
        info(t('rpm-ostree behält das aktuelle und das vorherige Systemabbild (zum Zurückgehen). Nichts zu tun.',
               'rpm-ostree keeps the current and the previous system image (to go back). Nothing to do.'))
        return
    elif pm == 'nix':
        info(t('Alte NixOS-Generationen belegen Platz, dienen aber zum Zurückgehen. Aufräumen: sudo nix-collect-garbage --delete-older-than 30d',
               'Old NixOS generations take up space but let you go back. Clean up: sudo nix-collect-garbage --delete-older-than 30d'))
        return
    elif pm == 'portage':
        info(t('Gentoo: überflüssige Pakete mit sudo emerge -a --depclean entfernen (fragt vorher).', 'Gentoo: remove unneeded packages with sudo emerge -a --depclean (asks first).'))
        return
    else:
        rc, o = run(['pacman', '-Qdtq'], errors=False)
        weg = [l for l in o.split() if PKG_RE.match(l)]
        if not weg:
            ok(t('Keine verwaisten Pakete.', 'No orphaned packages.'))
            return
        info(t('{0} verwaiste Pakete: {1}', '{0} orphaned packages: {1}').format(len(weg), ', '.join(weg[:40])))
        if S.args.dry or not ask(t('Diese Pakete entfernen?', 'Remove these packages?')):
            return
        rc = stream(['pacman', '-Rns', '--noconfirm'] + weg)
    if rc == 0:
        ok(t('Überflüssige Pakete entfernt.', 'Unneeded packages removed.'))
    else:
        note(t('Der Paketmanager meldet Code {0}.', 'The package manager reports code {0}.').format(rc))


def mod_repair():
    pm = pkg_manager()
    if not pm:
        note(t(*NO_PM))
        return
    info(t('Hilft, wenn Updates hängen oder mit Fehlern abbrechen. Installierte Programme bleiben erhalten.',
           'Helps when updates hang or stop with errors. Installed programs stay.'))
    if pm == 'steamos':
        info(t('SteamOS hat keine Paketverwaltung zum Reparieren. Hängt ein Update: Neustart, dann in Steam erneut nach Updates suchen. '
               'Im Notfall: Wiederherstellungsabbild von Valve mit "Repair SteamOS" (help.steampowered.com, "SteamOS Installation and Repair").',
               'SteamOS has no package management to repair. If an update hangs: restart, then check for updates again in Steam. '
               'In an emergency: Valve\'s recovery image with "Repair SteamOS" (help.steampowered.com, "SteamOS Installation and Repair").'))
        return
    if pm == 'apt':
        rc, o = run(['dpkg', '--audit'], show=True)
        if not o.strip():
            ok(t('dpkg meldet keine halb installierten Pakete.', 'dpkg reports no half-installed packages.'))
        if S.args.dry:
            skipped()
            return
        if not ask(t('Paketverwaltung jetzt reparieren (dpkg --configure -a, apt-get -f install, Cache leeren, Paketlisten neu laden)?',
                     'Repair package management now (dpkg --configure -a, apt-get -f install, clear cache, reload package lists)?')):
            info(t('Nicht repariert.', 'Not repaired.'))
            return
        codes = [stream(['dpkg', '--configure', '-a'], env=apt_env()), stream(['apt-get', '-y', '-f', 'install'], env=apt_env()),
                 stream(['apt-get', 'clean'], env=apt_env()), stream(['apt-get', 'update'], env=apt_env())]
    elif pm == 'dnf':
        d = dnf_cmd()
        run([d, 'check'], timeout=600, show=True)
        if S.args.dry:
            skipped()
            return
        if not ask(t('Paketverwaltung jetzt reparieren (Cache leeren und neu laden)?', 'Repair package management now (clear and reload cache)?')):
            info(t('Nicht repariert.', 'Not repaired.'))
            return
        codes = [stream([d, 'clean', 'all']), stream([d, 'makecache'])]
    elif pm == 'zypper':
        if S.args.dry:
            run(['zypper', '--non-interactive', 'verify', '--dry-run'], timeout=600, show=True)
            skipped()
            return
        if not ask(t('Paketverwaltung jetzt reparieren (Cache leeren, Quellen neu laden, Abhängigkeiten prüfen)?',
                     'Repair package management now (clear cache, reload sources, check dependencies)?')):
            info(t('Nicht repariert.', 'Not repaired.'))
            return
        codes = [stream(['zypper', '--non-interactive', 'clean', '--all']), stream(['zypper', '--non-interactive', 'refresh', '--force']),
                 stream(['zypper', '--non-interactive', 'verify'])]
    elif pm in ('apk', 'xbps', 'eopkg', 'ostree', 'transactional'):
        steps = {'apk': [['apk', 'fix'], ['apk', 'update']], 'xbps': [['xbps-pkgdb', '-a'], ['xbps-reconfigure', '-a'], ['xbps-install', '-S']],
                 'eopkg': [['eopkg', 'rdb', '-y'], ['eopkg', 'ur']], 'ostree': [['rpm-ostree', 'cleanup', '-m'], ['rpm-ostree', 'refresh-md']],
                 'transactional': [['transactional-update', '--non-interactive', 'cleanup'], ['zypper', '--non-interactive', 'refresh']]}[pm]
        if S.args.dry:
            info(t('Würde ausführen: {0}', 'Would run: {0}').format(' ; '.join(' '.join(x) for x in steps)))
            skipped()
            return
        if not ask(t('Paketverwaltung jetzt reparieren ({0})?', 'Repair package management now ({0})?').format(' ; '.join(' '.join(x) for x in steps))):
            info(t('Nicht repariert.', 'Not repaired.'))
            return
        codes = [stream(x) for x in steps]
    elif pm in ('nix', 'portage'):
        info(t('Für NixOS und Gentoo gibt es hier keine automatische Reparatur. NixOS: nix-store --verify --repair. Gentoo: emerge --sync, dann emerge -auDN @world.',
               'There is no automatic repair for NixOS and Gentoo here. NixOS: nix-store --verify --repair. Gentoo: emerge --sync, then emerge -auDN @world.'))
        return
    else:
        lock = '/var/lib/pacman/db.lck'
        busy = any(p in ('pacman', 'yay', 'paru', 'pamac') for p in process_names())
        if os.path.exists(lock):
            if busy:
                info(t('pacman läuft gerade, die Sperrdatei wird nicht angefasst.', 'pacman is running, the lock file is left alone.'))
            else:
                note(t('Alte Sperrdatei gefunden: {0}', 'Stale lock file found: {0}').format(lock))
        if S.args.dry:
            skipped()
            return
        if not ask(t('Paketverwaltung jetzt reparieren (alte Sperrdatei löschen, Paketlisten neu laden)?', 'Repair package management now (delete stale lock file, reload package lists)?')):
            info(t('Nicht repariert.', 'Not repaired.'))
            return
        if os.path.exists(lock) and not busy:
            os.unlink(lock)
            ok(t('Sperrdatei gelöscht.', 'Lock file deleted.'))
        codes = [stream(['pacman', '-Syy'])]
    if all(c == 0 for c in codes):
        ok(t('Paketverwaltung repariert. Danach Modul "Systemupdates" erneut starten.', 'Package management repaired. Then run the module "System updates" again.'))
    else:
        note(t('Mindestens ein Schritt meldet einen Fehler, Details im Protokoll.', 'At least one step reports an error, details in the log.'))


# ---------------------------------------------------------------
# Self-update: new version from GitHub, checked before it replaces this file
# ---------------------------------------------------------------
def version_parts(v):
    return [int(x) for x in re.findall(r'\d+', v or '')]


def is_newer(new, old):
    a, b = version_parts(new), version_parts(old)
    n = max(len(a), len(b))
    return (a + [0] * (n - len(a))) > (b + [0] * (n - len(b)))


def download(url, first=0, timeout=20):
    """Bytes of a URL; first > 0 only fetches the start of the file (enough for the version)."""
    req = urllib.request.Request(url, headers={'User-Agent': 'PC-Maintenance-Updater'})
    if first:
        req.add_header('Range', 'bytes=0-{0}'.format(first - 1))
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def version_in(text):
    m = re.search(r"^VERSION = '([^']+)'", text, re.M)
    return m.group(1) if m else None


def online_version(timeout=20):
    return version_in(download(REPO_RAW + 'linux/pc_maintenance.py', 16384, timeout).decode('utf-8', 'replace'))


def check_update_quietly():
    """Once a day when the menu starts; a few seconds at most; no internet = no message."""
    if not S.cfg.get('update_check', True):
        return
    today = dt.date.today().isoformat()
    if S.cfg.get('update_checked') == today:
        return
    try:
        v = online_version(4)
    except Exception:
        return
    S.cfg['update_available'] = v if v and is_newer(v, VERSION) else None
    S.cfg['update_checked'] = today
    save_cfg()


def check_new_file(data, version):
    """None if the downloaded program is fine, otherwise the reason."""
    if len(data) < 50000:
        return t('Datei zu klein (Download unvollständig?).', 'File too small (download incomplete?).')
    try:
        text = data.decode('utf-8')
    except UnicodeDecodeError:
        return t('Datei ist kein UTF-8-Text.', 'File is not UTF-8 text.')
    if version_in(text) != version:
        return t('Versionsnummer in der Datei passt nicht.', 'Version number in the file does not match.')
    if 'def main(' not in text or 'PC Maintenance (Linux)' not in text:
        return t('Datei sieht nicht wie PC Maintenance aus.', 'File does not look like PC Maintenance.')
    try:
        compile(text, 'pc_maintenance.py', 'exec')
    except SyntaxError as ex:
        return t('Syntaxfehler in der neuen Datei: {0}', 'Syntax error in the new file: {0}').format(ex)
    return None


def replace_file(path, data, keep_backup):
    st = os.stat(path) if os.path.exists(path) else None
    if keep_backup and st:
        shutil.copy2(path, path + '.bak')
    tmp = path + '.new'
    with open(tmp, 'wb') as f:
        f.write(data)
    if st:
        os.chmod(tmp, st.st_mode & 0o7777)
        if os.geteuid() == 0:
            try:
                os.chown(tmp, st.st_uid, st.st_gid)
                if keep_backup:
                    os.chown(path + '.bak', st.st_uid, st.st_gid)
            except OSError:
                pass
    os.replace(tmp, path)


def self_update(restart=False):
    step(t('Selbst-Update', 'Self-update'))
    script = os.path.abspath(__file__)
    folder = os.path.dirname(script)
    try:
        v = online_version()
    except Exception as ex:
        note(t('Online-Version nicht abrufbar (Internet?): {0}', 'Online version not available (internet?): {0}').format(ex))
        return 1
    if not v:
        note(t('Online-Version nicht erkennbar, nichts geändert.', 'Online version not recognizable, nothing changed.'))
        return 1
    info(t('Installiert: {0}   Auf GitHub: {1}', 'Installed: {0}   On GitHub: {1}').format(VERSION, v))
    S.cfg['update_checked'] = dt.date.today().isoformat()
    if not is_newer(v, VERSION):
        S.cfg['update_available'] = None
        save_cfg()
        ok(t('PC Maintenance ist aktuell.', 'PC Maintenance is up to date.'))
        return 0
    S.cfg['update_available'] = v
    save_cfg()
    if S.args.dry:
        info(t('Nur anzeigen: nichts installiert.', 'Display only: nothing installed.'))
        return 0
    if os.path.isdir(os.path.join(folder, '..', '.git')) or os.path.isdir(os.path.join(folder, '.git')):
        info(t('Dieser Ordner ist ein Git-Klon. Bitte dort mit "git pull" aktualisieren, damit Git nicht durcheinanderkommt.',
               'This folder is a Git clone. Please update it there with "git pull" so Git does not get confused.'))
        return 0
    if not os.access(folder, os.W_OK):
        note(t('Keine Schreibrechte im Programmordner {0}.', 'No write access to the program folder {0}.').format(folder))
        return 1
    if not ((S.args.self_update and S.args.unattended) or ask(t('Version {0} jetzt herunterladen und installieren?', 'Download and install version {0} now?').format(v))):
        info(t('Nicht aktualisiert.', 'Not updated.'))
        return 0
    try:
        info(t('Lade herunter ...', 'Downloading ...'))
        data = download(REPO_RAW + 'linux/pc_maintenance.py', timeout=120)
        starter = download(REPO_RAW + 'linux/start-pc-maintenance.sh', timeout=60)
    except Exception as ex:
        note(t('Download fehlgeschlagen: {0}', 'Download failed: {0}').format(ex))
        return 1
    reason = check_new_file(data, v)
    if reason:
        note(t('Neue Datei abgelehnt, nichts geändert: {0}', 'New file rejected, nothing changed: {0}').format(reason))
        return 1
    try:
        replace_file(script, data, True)
        if starter.startswith(b'#!/bin/sh') and b'pc_maintenance.py' in starter:
            replace_file(os.path.join(folder, 'start-pc-maintenance.sh'), starter, False)
    except OSError as ex:
        note(t('Installation fehlgeschlagen: {0}', 'Installation failed: {0}').format(ex))
        return 1
    S.cfg['update_available'] = None
    save_cfg()
    ok(t('Version {0} installiert. Die alte Fassung liegt als {1}.', 'Version {0} installed. The old version is kept as {1}.').format(v, script + '.bak'))
    if restart:
        info(t('PC Maintenance startet neu ...', 'PC Maintenance is restarting ...'))
        close_log()
        time.sleep(1)
        os.execv(sys.executable, [sys.executable, script] + [a for a in sys.argv[1:] if a not in ('--self-update', '--selbst-update')])
    return 0


# ---------------------------------------------------------------
# Remote query over SSH (read only): the status of other Linux PCs as a report
# ---------------------------------------------------------------
MARK = '@@PCM-STATUS@@'


def status_json():
    """Runs on the remote PC (started via ssh with --status-json): print the status as JSON, nothing else."""
    print(MARK + json.dumps(get_status(), ensure_ascii=False) + MARK)
    return 0


def remote_query(hosts):
    if not which('ssh'):
        note(t('ssh fehlt (Paket "openssh" bzw. "openssh-client").', 'ssh is missing (package "openssh" or "openssh-client").'))
        return 1
    with open(os.path.abspath(__file__), 'rb') as f:
        src = f.read()
    step(t('Fernabfrage über SSH (nur lesend)', 'Remote query over SSH (read only)'))
    info(t('Auf dem Ziel-PC muss ein SSH-Server laufen und python3 installiert sein. Dort wird nichts installiert oder geändert.',
           'The target PC needs a running SSH server and python3. Nothing is installed or changed there.'))
    fails = 0
    for h in [x for x in re.split(r'[,;\s]+', ' '.join(hosts)) if x]:
        sub(h)
        cmd = ['ssh', '-o', 'ConnectTimeout=10', h, 'python3 - --status-json --lang ' + LANG]
        try:
            p = subprocess.run(cmd, input=src, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300)
        except subprocess.TimeoutExpired:
            note(t('{0}: keine Antwort (Zeitlimit).', '{0}: no answer (time limit).').format(h))
            fails += 1
            continue
        out = p.stdout.decode('utf-8', 'replace')
        m = re.search(re.escape(MARK) + '(.*)' + re.escape(MARK), out, re.S)
        if not m:
            err = p.stderr.decode('utf-8', 'replace').strip().splitlines()
            note(t('{0} nicht erreichbar oder python3 fehlt dort: {1}', '{0} not reachable or python3 missing there: {1}').format(
                h, err[-1] if err else 'ssh exit {0}'.format(p.returncode)))
            fails += 1
            continue
        try:
            s = json.loads(m.group(1))
        except ValueError:
            note(t('{0}: Antwort nicht lesbar.', '{0}: answer not readable.').format(h))
            fails += 1
            continue
        show_status(s)
        ok(t('Bericht: {0}.html', 'Report: {0}.html').format(write_report(s)))
    return 1 if fails else 0


def mod_drivers():
    sub(t('Geräte ohne Treiber', 'Devices without a driver'))
    rc, o = run(['lspci', '-k'], errors=False) if which('lspci') else (127, '')
    if rc == 127:
        info(t('lspci fehlt (Paket "pciutils").', 'lspci missing (package "pciutils").'))
    wichtig = re.compile(r'VGA|3D controller|Display|Network|Ethernet|Wireless|Audio|USB controller|SATA|Non-Volatile|NVMe|Bluetooth', re.I)
    ohne, gpus = [], []
    for block in re.split(r'\n(?=\S)', o):
        if not block.strip():
            continue
        first = block.splitlines()[0]
        m = re.search(r'Kernel driver in use:\s*(\S+)', block)
        if re.search(r'VGA|3D controller|Display controller', first):
            gpus.append((first.split(': ', 1)[-1], m.group(1) if m else None))
        if wichtig.search(first) and not m:
            ohne.append(first.split(' ', 1)[-1])
    for d in ohne:
        note(t('Kein Treiber geladen: {0}', 'No driver loaded: {0}').format(d))
    if rc == 0 and not ohne:
        ok(t('Alle wichtigen Geräte haben einen Treiber.', 'All important devices have a driver.'))
    for name, drv in gpus:
        info(t('Grafik: {0} - Treiber: {1}', 'Graphics: {0} - driver: {1}').format(name, drv or '-'))
        if 'NVIDIA' in name.upper() and is_steamos():
            note(t('SteamOS mit NVIDIA-Grafik: Valve unterstützt das (Stand Ende 2026) nicht offiziell, nur AMD. Spiele können ruckeln oder nicht starten. '
                   'Für NVIDIA ist z. B. Bazzite gedacht (wird von diesem Programm ebenfalls unterstützt).',
                   'SteamOS with NVIDIA graphics: Valve does not officially support it (as of late 2026), only AMD. Games may stutter or not start. '
                   'Bazzite, for example, is made for NVIDIA (also supported by this program).'))
        elif drv == 'nouveau' and 'NVIDIA' in name.upper():
            info(t('Der freie nouveau-Treiber ist aktiv. Für Spiele und volle Leistung den NVIDIA-Treiber der Distribution installieren.',
                   'The free nouveau driver is active. For games and full performance install the distribution\'s NVIDIA driver.'))

    sub(t('Fehlende Firmware', 'Missing firmware'))
    if which('journalctl') and systemd_running():
        rc, k = run(['journalctl', '-k', '-b', '--no-pager', '-q', '-o', 'cat'], timeout=60)
    else:
        rc, k = run(['dmesg'], timeout=60)
    fw = sorted(set(re.findall(r'Direct firmware load for (\S+) failed', k) + re.findall(r'firmware: failed to load (\S+)', k)))
    for f in fw:
        note(t('Firmware fehlt: {0}', 'Firmware missing: {0}').format(f))
    if fw and is_steamos():
        info(t('Firmware kommt bei SteamOS mit den Systemupdates. Gerät in Valves SteamOS-GitHub melden (github.com/ValveSoftware/SteamOS), wenn es so bleibt.',
               'On SteamOS firmware comes with the system updates. Report the device on Valve\'s SteamOS GitHub (github.com/ValveSoftware/SteamOS) if it stays like this.'))
    elif fw:
        info(t('Meist hilft das Firmware-Paket der Distribution: linux-firmware (Arch, Fedora, Ubuntu, Alpine), firmware-linux-nonfree (Debian), kernel-firmware-* (openSUSE).',
               'Usually the distribution\'s firmware package helps: linux-firmware (Arch, Fedora, Ubuntu, Alpine), firmware-linux-nonfree (Debian), kernel-firmware-* (openSUSE).'))
    elif k.strip():
        ok(t('Keine fehlende Firmware gemeldet.', 'No missing firmware reported.'))
    else:
        info(t('Kernel-Meldungen nicht lesbar.', 'Kernel messages not readable.'))

    sub(t('Zusätzliche Kernel-Module (DKMS)', 'Extra kernel modules (DKMS)'))
    if which('dkms'):
        rc, o = run(['dkms', 'status'], show=True)
        rel = platform.release()
        mods, fertig = set(), set()
        for line in o.splitlines():
            name = re.split(r'[,/:]', line.strip(), maxsplit=1)[0].strip()
            if not name:
                continue
            mods.add(name)
            if rel in line and 'installed' in line:
                fertig.add(name)
        for name in sorted(mods - fertig):
            note(t('DKMS-Modul nicht für den laufenden Kernel {0} installiert: {1}', 'DKMS module not installed for the running kernel {0}: {1}').format(rel, name))
    else:
        info(t('DKMS ist nicht installiert (nur nötig für Treiber außerhalb des Kernels, z. B. NVIDIA, VirtualBox).',
               'DKMS is not installed (only needed for drivers outside the kernel, e.g. NVIDIA, VirtualBox).'))

    vorhanden = set(module_dirs())
    for name, kv, st in dkms_entries():
        if kv and kv not in vorhanden:
            info(t('DKMS-Eintrag für einen nicht mehr installierten Kernel: {0} ({1}). Aufräumen: sudo dkms remove {0} -k {1}',
                   'DKMS entry for a kernel that is no longer installed: {0} ({1}). Clean up: sudo dkms remove {0} -k {1}').format(name, kv))
    check_module_dirs(pkg_manager())

    sub(t('Treiber-Werkzeuge der Distribution', 'Driver tools of the distribution'))
    if which('ubuntu-drivers'):
        run(['ubuntu-drivers', 'list'], timeout=120, show=True)
        info(t('Empfohlene Treiber installieren: sudo ubuntu-drivers install', 'Install recommended drivers: sudo ubuntu-drivers install'))
    elif which('mhwd'):
        run(['mhwd', '-li'], timeout=120, show=True)
    else:
        info(t('Treiber-Updates kommen unter Linux mit dem Kernel und linux-firmware, also über das Modul "Systemupdates".',
               'On Linux, driver updates come with the kernel and linux-firmware, i.e. through the module "System updates".'))


# ---------------------------------------------------------------
# Treiber unter Linux: Kernel-Modul-Ordner, DKMS, Inventur
# Gegenstück zum Windows-Treiberspeicher sind die Ordner /usr/lib/modules/<Version>. Bleibt nach dem Entfernen
# eines Kernels ein Ordner liegen (oft DKMS-Reste), gehört er zu keinem Kernel mehr.
# ---------------------------------------------------------------
OWNER_CMDS = {'apt': ['dpkg', '-S'], 'dnf': ['rpm', '-qf'], 'zypper': ['rpm', '-qf'], 'pacman': ['pacman', '-Qo']}


def module_dirs():
    """{Version: echter Pfad} aller Kernel-Modul-Ordner (/lib/modules ist oft ein Link auf /usr/lib/modules)."""
    res = {}
    for base in ('/usr/lib/modules', '/lib/modules'):
        try:
            names = sorted(os.listdir(base))
        except OSError:
            continue
        for v in names:
            path = os.path.realpath(os.path.join(base, v))
            if os.path.isdir(path) and path not in res.values():
                res.setdefault(v, path)
    return res


def kernel_image_present(ver, path):
    for c in (os.path.join(path, 'vmlinuz'), os.path.join(path, 'vmlinux'), '/boot/vmlinuz-' + ver, '/boot/vmlinux-' + ver,
              '/boot/kernel-' + ver, '/boot/Image-' + ver, '/boot/bzImage-' + ver):
        if os.path.exists(c):
            return True
    pb = read(os.path.join(path, 'pkgbase')).strip()   # Arch: Kernel-Abbild heißt nach dem Paket, z. B. vmlinuz-linux
    return bool(pb and os.path.exists('/boot/vmlinuz-' + pb) and os.path.exists(os.path.join(path, 'modules.dep')))


def module_dir_report(pm):
    """Je Modul-Ordner: Version, Pfad, Kernel da?, Paket-Eigentum (True/False/None = unbekannt), Größe, Stufe."""
    running = platform.release()
    rows = []
    for ver, path in sorted(module_dirs().items()):
        kernel = kernel_image_present(ver, path)
        owned = None
        cmd = OWNER_CMDS.get(pm)
        if cmd and which(cmd[0]):
            owned = False
            for q in sorted({path, '/lib/modules/' + ver, '/usr/lib/modules/' + ver}):   # dpkg kennt bei /usr-Merge oft nur /lib/...
                rc, o = run(cmd + [q], errors=False)
                if rc == 0 and o.strip():
                    owned = True
                    break
        if ver == running:
            stage = 'running'
        elif kernel or owned:
            stage = 'kernel'
        elif owned is False:
            stage = 'auto'      # kein Kernel, keinem Paket zugeordnet: Rest eines entfernten Kernels
        else:
            stage = 'report'    # Eigentümer nicht prüfbar (z. B. Alpine, Void): nur melden
        rows.append({'ver': ver, 'path': path, 'kernel': kernel, 'owned': owned, 'size': dir_size(path), 'stage': stage})
    if rows and not any(r['kernel'] for r in rows):
        # Kein einziges Kernel-Abbild gefunden (z. B. /boot nicht eingehängt): dann lieber nichts als "Rest" werten
        for r in rows:
            if r['stage'] == 'auto':
                r['stage'] = 'report'
    return rows


def stage_text(st):
    return {'running': t('laufender Kernel', 'running kernel'),
            'kernel': t('Kernel installiert, bleibt', 'kernel installed, stays'),
            'auto': t('Rest ohne Kernel (wird entfernt)', 'leftover without kernel (will be removed)'),
            'report': t('ohne Kernel, nicht sicher prüfbar: nur melden', 'without kernel, cannot be checked safely: report only')}.get(st, st)


def remove_module_dirs(rows):
    """Sichert jeden Ordner als tar.gz unter ~/.local/share/pc-maintenance/backups, dann löschen. Ohne Sicherung kein Löschen."""
    import tarfile
    bdir = os.path.join(S.data, 'backups')
    make_dir(bdir)
    removed = 0
    for r in rows:
        free = shutil.disk_usage(bdir).free
        if free < r['size'] * 1.2 + 50 * 1024 ** 2:
            note(t('Zu wenig Platz für die Sicherung von {0}, Ordner bleibt.', 'Not enough space to back up {0}, folder stays.').format(r['path']))
            continue
        ziel = os.path.join(bdir, 'modules-{0}-{1}.tar.gz'.format(r['ver'], time.strftime('%Y-%m-%d_%H-%M')))
        try:
            with tarfile.open(ziel, 'w:gz') as tf:
                tf.add(r['path'], arcname=r['path'].lstrip('/'))
            own(ziel)
            if os.path.getsize(ziel) <= 0:
                raise OSError('empty')
        except (OSError, tarfile.TarError) as e:
            note(t('Sicherung von {0} fehlgeschlagen ({1}), Ordner bleibt.', 'Backup of {0} failed ({1}), folder stays.').format(r['path'], e))
            continue
        try:
            shutil.rmtree(r['path'])
            for link in ('/lib/modules/' + r['ver'],):
                if os.path.islink(link) and not os.path.exists(link):
                    os.unlink(link)
            ok(t('{0} entfernt ({1} MB). Sicherung: {2}', '{0} removed ({1} MB). Backup: {2}').format(r['path'], num(r['size'] / 1024 ** 2), ziel))
            removed += 1
        except OSError as e:
            note(t('{0} nicht entfernt: {1}', '{0} not removed: {1}').format(r['path'], e))
    if removed:
        info(t('Rückgängig: sudo tar -xzf <Sicherung> -C /', 'To undo: sudo tar -xzf <backup> -C /'))
    return removed


def dkms_entries():
    """[(Modul/Version, Kernel oder '', Status)] aus "dkms status"."""
    if not which('dkms'):
        return []
    rc, o = run(['dkms', 'status'], errors=False)
    res = []
    for line in o.splitlines():
        line = line.strip()
        if not line:
            continue
        m = re.match(r'^([^,:]+?)[,/]\s*([^,:]+?)(?:,\s*([^,:]+?))?(?:,\s*[^,:]+)?:\s*(.+)$', line)
        if m:
            name = m.group(1) + '/' + m.group(2)
            res.append((name, m.group(3) or '', m.group(4).strip()))
    return res


def pci_devices():
    """[(Beschreibung, Treiber oder None)] aus lspci -k."""
    rc, o = run(['lspci', '-k'], errors=False) if which('lspci') else (127, '')
    res = []
    for block in re.split(r'\n(?=\S)', o):
        if not block.strip():
            continue
        first = block.splitlines()[0]
        m = re.search(r'Kernel driver in use:\s*(\S+)', block)
        res.append((first.split(' ', 1)[-1], m.group(1) if m else None))
    return res


def usb_without_driver():
    """USB-Schnittstellen ohne Treiber (Hubs zählen nicht)."""
    res = []
    for p in sorted(glob.glob('/sys/bus/usb/devices/*:*')):
        if os.path.exists(os.path.join(p, 'driver')):
            continue
        if read(os.path.join(p, 'bInterfaceClass')).strip() == '09':
            continue
        dev = os.path.dirname(os.path.realpath(p))
        name = ' '.join(x for x in (read(os.path.join(dev, 'manufacturer')).strip(), read(os.path.join(dev, 'product')).strip()) if x)
        ids = '{0}:{1}'.format(read(os.path.join(dev, 'idVendor')).strip(), read(os.path.join(dev, 'idProduct')).strip())
        res.append('{0} ({1})'.format(name or t('unbekannt', 'unknown'), ids))
    return sorted(set(res))


def out_of_tree_modules():
    """Geladene Module außerhalb des Kernels (taint O = fremd, P = proprietär, E = unsigniert)."""
    res = []
    for p in sorted(glob.glob('/sys/module/*/taint')):
        tt = read(p).strip()
        if tt and re.search(r'[OPE]', tt):
            res.append('{0} ({1})'.format(os.path.basename(os.path.dirname(p)), tt))
    return res


def mod_driver_inventory():
    pm = pkg_manager()
    lines = [t('Treiber-Inventur {0}, {1}', 'Driver inventory {0}, {1}').format(platform.node(), time.strftime('%Y-%m-%d %H:%M')),
             t('Kernel: {0}', 'Kernel: {0}').format(platform.release())]
    pci = pci_devices()
    usb = usb_without_driver()
    if which('journalctl') and systemd_running():
        rc, k = run(['journalctl', '-k', '-b', '--no-pager', '-q', '-o', 'cat'], timeout=60)
    else:
        rc, k = run(['dmesg'], timeout=60)
    fw = sorted(set(re.findall(r'Direct firmware load for (\S+) failed', k) + re.findall(r'firmware: failed to load (\S+)', k)))
    mods = module_dir_report(pm) if pm not in ('steamos', 'ostree', 'nix') else []
    dk = dkms_entries()
    oot = out_of_tree_modules()
    sections = [
        (t('1. Geräte ohne Treiber (PCI und USB)', '1. Devices without a driver (PCI and USB)'),
         ['PCI: ' + d for d, drv in pci if not drv] + ['USB: ' + u for u in usb]),
        (t('2. Fehlende Firmware laut Kernel', '2. Missing firmware according to the kernel'), fw),
        (t('3. Kernel-Modul-Ordner', '3. Kernel module folders'),
         ['{0}  {1}  {2} MB  {3}'.format(r['ver'], r['path'], num(r['size'] / 1024 ** 2), stage_text(r['stage'])) for r in mods]),
        (t('4. DKMS-Module', '4. DKMS modules'), ['{0}  {1}  {2}'.format(n, kv or '-', st) for n, kv, st in dk]),
        (t('5. Geräte mit Treiber (PCI)', '5. Devices with a driver (PCI)'), ['{0}  ->  {1}'.format(d, drv) for d, drv in pci if drv]),
        (t('6. Geladene Module außerhalb des Kernels', '6. Loaded modules outside the kernel'), oot),
    ]
    for title, items in sections:
        info('{0}: {1}'.format(title, len(items)))
        lines += ['', '== {0} ({1}) =='.format(title, len(items))] + ['  ' + x for x in items]
    if not which('lspci'):
        info(t('lspci fehlt (Paket "pciutils"), PCI-Geräte fehlen im Bericht.', 'lspci missing (package "pciutils"), PCI devices are missing from the report.'))
    path = os.path.join(report_dir(), 'driver-inventory_{0}.txt'.format(time.strftime('%Y-%m-%d_%H-%M')))
    try:
        write_text(path, '\n'.join(lines) + '\n')
        own(path)
        ok(t('Bericht: {0}', 'Report: {0}').format(path))
    except OSError as e:
        note(t('Bericht nicht geschrieben: {0}', 'Report not written: {0}').format(e))
    info(t('Ein "Problemgeräte"-Modul wie unter Windows gibt es unter Linux nicht: Geräte ohne Treiber stehen oben, entfernt wird dabei nichts.',
           'There is no "problem devices" module like on Windows: devices without a driver are listed above, nothing is removed.'))


def check_module_dirs(pm):
    sub(t('Alte Kernel-Modul-Ordner', 'Old kernel module folders'))
    if pm in ('steamos', 'ostree', 'nix', 'transactional'):
        info(t('Bei diesem System verwaltet das Systemabbild die Kernel-Module, hier wird nichts entfernt.', 'On this system the system image manages the kernel modules, nothing is removed here.'))
        return
    rows = module_dir_report(pm)
    auto = [r for r in rows if r['stage'] == 'auto']
    rep = [r for r in rows if r['stage'] == 'report']
    info(t('{0} Modul-Ordner, davon {1} ohne Kernel.', '{0} module folders, {1} of them without a kernel.').format(len(rows), len(auto) + len(rep)))
    for r in rep:
        info(t('Ohne Kernel, nicht sicher prüfbar (bleibt): {0} ({1} MB)', 'Without kernel, cannot be checked safely (stays): {0} ({1} MB)').format(r['path'], num(r['size'] / 1024 ** 2)))
    if not auto:
        if not rep:
            ok(t('Keine Reste entfernter Kernel.', 'No leftovers of removed kernels.'))
        return
    table(auto, [(t('Version', 'Version'), lambda r: r['ver']), (t('Ordner', 'Folder'), lambda r: r['path']),
                 ('MB', lambda r: num(r['size'] / 1024 ** 2)), (t('Bewertung', 'Rating'), lambda r: stage_text(r['stage']))])
    if S.args.dry:
        info(t('Nur anzeigen: {0} Ordner würden entfernt (vorher als tar.gz gesichert).', 'Display only: {0} folders would be removed (backed up as tar.gz first).').format(len(auto)))
        return
    if S.args.unattended or ask(t('{0} Reste entfernter Kernel entfernen (vorher wird gesichert)?', 'Remove {0} leftovers of removed kernels (a backup is made first)?').format(len(auto))):
        remove_module_dirs(auto)
    else:
        info(t('Nicht entfernt.', 'Not removed.'))


def mod_integrity():
    pm = pkg_manager()
    info(t('Vergleicht installierte Systemdateien mit den Prüfsummen der Pakete (nur lesen, kann einige Minuten dauern). Geänderte Einstellungsdateien unter /etc zählen nicht.',
           'Compares installed system files with the package checksums (read only, can take a few minutes). Changed settings files under /etc do not count.'))
    bad = []
    if pm == 'apt':
        if which('debsums'):
            rc, o = run(['debsums', '-s'], timeout=3600)
            bad = [m.group(1) for m in re.finditer(r'(/\S+)', o)]
        else:
            rc, o = run(['dpkg', '--verify'], timeout=3600)
            for line in o.splitlines():
                m = re.match(r'^(\S{9}|missing)\s+(c\s+)?(/.*)$', line)
                if m and not m.group(2) and ('5' in m.group(1) or m.group(1) == 'missing'):
                    bad.append(m.group(3))
    elif pm == 'ostree':
        info(t('Das Systemabbild ist schreibgeschützt. Gründliche Prüfung des Abbilds: sudo ostree fsck', 'The system image is read-only. Thorough check of the image: sudo ostree fsck'))
        return
    elif pm == 'steamos':
        rc, o = run(['steamos-readonly', 'status']) if which('steamos-readonly') else (127, '')
        if 'disabled' in o:
            note(t('Der Schreibschutz von SteamOS ist ausgeschaltet. Wieder einschalten: sudo steamos-readonly enable',
                   'The SteamOS write protection is off. Turn it back on: sudo steamos-readonly enable'))
        else:
            ok(t('Das SteamOS-Systemabbild ist schreibgeschützt. Änderungen daran ersetzt das nächste Update.',
                 'The SteamOS system image is write-protected. The next update replaces any changes to it.'))
        return
    elif pm in ('dnf', 'zypper', 'transactional'):
        rc, o = run(['rpm', '-Va', '--nomtime'], timeout=3600)
        for line in o.splitlines():
            m = re.match(r'^(\S+)\s+([cdglr]\s+)?(/.*)$', line)
            if m and not m.group(2) and ('5' in m.group(1) or m.group(1) == 'missing'):
                bad.append(m.group(3))
    elif pm == 'pacman':
        rc, o = run(['pacman', '-Qkk'], timeout=3600)
        for line in o.splitlines():
            m = re.search(r': (/\S+) \((.*?)\)', line)
            if m and re.search(r'checksum mismatch|No such file', m.group(2)):
                bad.append(m.group(1))
    elif pm == 'apk':
        rc, o = run(['apk', 'audit', '--system'], timeout=3600)
        bad = ['/' + l.split(None, 1)[1].lstrip('/') for l in o.splitlines() if l[:2] in ('U ', 'D ')]
    elif pm == 'xbps':
        rc, o = run(['xbps-pkgdb', '-a'], timeout=3600)
        bad = [m.group(1).rstrip('.') for m in re.finditer(r'(?:hash mismatch|cannot access) for (/\S+)', o)]
    elif pm == 'nix':
        rc, o = run(['nix-store', '--verify', '--check-contents'], timeout=3600)
        bad = re.findall(r"path '([^']+)' was modified", o)
    else:
        info(t('Für dieses System gibt es hier keine Prüfung.', 'There is no check for this system here.'))
        return
    # /etc = own settings; /run, /var/cache etc. = changing data; docs and man pages are often left out on purpose
    skip = ('/etc/', '/run/', '/var/run/', '/var/cache/', '/var/log/', '/var/lib/', '/var/tmp/', '/tmp/', '/dev/', '/proc/', '/sys/',
            '/usr/share/doc', '/usr/share/man', '/usr/share/info', '/usr/share/locale', '/usr/share/gtk-doc', '/usr/share/help')
    bad = sorted(set(b for b in bad if not (b + '/').startswith(skip) and b.rstrip('/') not in ('/run', '/var/run', '/tmp')))
    if not bad:
        ok(t('Keine veränderten oder fehlenden Systemdateien gefunden.', 'No changed or missing system files found.'))
        return
    note(t('{0} Systemdateien sind verändert oder fehlen:', '{0} system files are changed or missing:').format(len(bad)))
    for b in bad[:25]:
        _w('     ' + b)
    if len(bad) > 25:
        _w('     ...')
    fix = {'apt': 'sudo apt-get install --reinstall <paket>', 'dnf': 'sudo dnf reinstall <paket>', 'zypper': 'sudo zypper install -f <paket>',
           'pacman': 'sudo pacman -S <paket>', 'transactional': 'sudo transactional-update pkg install -f <paket>', 'apk': 'sudo apk fix <paket>', 'xbps': 'sudo xbps-install -f <paket>', 'nix': 'sudo nix-store --verify --repair'}.get(pm, '')
    info(t('Das kann harmlos sein (z. B. von Hand geänderte Dateien). Bei Problemen das betroffene Paket neu installieren: {0}',
           'This can be harmless (e.g. files changed by hand). If there are problems, reinstall the affected package: {0}').format(
        fix if LANG == 'de' else fix.replace('<paket>', '<package>')))


def clamav_age():
    rc, o = run(['clamscan', '--version'])
    m = re.search(r'/\d+/(.+)$', o.strip())
    if not m:
        return None
    for fmt in ('%a %b %d %H:%M:%S %Y', '%a %b  %d %H:%M:%S %Y'):
        try:
            return (dt.datetime.now() - dt.datetime.strptime(m.group(1).strip(), fmt)).days
        except ValueError:
            continue
    return None


def mod_virus():
    if not which('clamscan'):
        info(t('ClamAV ist nicht installiert (Paket "clamav"). Unter Linux sind Viren selten; ein Scan lohnt sich vor allem, wenn du Dateien an Windows-PCs weitergibst.',
               'ClamAV is not installed (package "clamav"). Viruses are rare on Linux; a scan is mainly useful if you pass files on to Windows PCs.'))
        return
    age = clamav_age()
    if age is not None:
        (note if age > 7 else info)(t('Virensignaturen: {0} Tage alt.', 'Virus signatures: {0} days old.').format(age))
    if S.args.dry:
        skipped()
        return
    if which('freshclam'):
        if 'freshclam' in process_names():
            info(t('Signaturen werden vom freshclam-Dienst automatisch aktualisiert.', 'Signatures are updated automatically by the freshclam service.'))
        else:
            rc = stream(['freshclam', '--quiet'])
            if rc == 0:
                ok(t('Signaturen aktualisiert.', 'Signatures updated.'))
            else:
                note(t('freshclam meldet Code {0} (Internet? Läuft freshclam schon?).', 'freshclam reports code {0} (internet? Is freshclam already running?).').format(rc))
    ziele = [p for p in (xdg_dir(S.home, 'DOWNLOAD', ('Downloads',)), '/tmp') if p and os.path.isdir(p)]
    info(t('Prüfe: {0} (kann dauern) ...', 'Scanning: {0} (can take a while) ...').format(', '.join(ziele)))
    rc, o = run(['clamscan', '-r', '-i', '--no-summary', '--max-filesize=200M'] + ziele, timeout=7200)
    funde = [l for l in o.splitlines() if l.endswith('FOUND')]
    for f in funde:
        note(t('Fund: {0}', 'Found: {0}').format(f))
    if rc == 0:
        ok(t('Keine Funde.', 'Nothing found.'))
    elif rc != 1:
        note(t('clamscan meldet Code {0}.', 'clamscan reports code {0}.').format(rc))
    if funde:
        info(t('Gefundene Dateien prüfen und löschen. ClamAV löscht nichts automatisch.', 'Check and delete the files found. ClamAV deletes nothing automatically.'))


def mod_security():
    colors = {'Gruen': '32', 'Gelb': '33', 'Rot': '31', 'Grau': '90'}
    rows = security_rows()
    for z in rows:
        _w('  {0:<12} {1:<32} {2}'.format('[' + light_word(z['Ampel']) + ']', z['Bereich'], z['Detail']), colors[z['Ampel']])
        if z['Ampel'] == 'Rot':
            S.notes += 1
    red = len([z for z in rows if z['Ampel'] == 'Rot'])
    if red == 0:
        ok(t('Keine roten Punkte.', 'No red items.'))
    else:
        info(t('{0} rote Punkte, bitte prüfen.', '{0} red items, please check.').format(red))


def mod_cleanup():
    before = free_bytes('/')
    pm = pkg_manager()
    sub(t('Paket-Cache', 'Package cache'))
    caches = {'apt': ['/var/cache/apt/archives'], 'dnf': ['/var/cache/dnf', '/var/cache/libdnf5'], 'zypper': ['/var/cache/zypp/packages'],
              'transactional': ['/var/cache/zypp/packages'], 'pacman': ['/var/cache/pacman/pkg'], 'apk': ['/var/cache/apk', '/etc/apk/cache'],
              'xbps': ['/var/cache/xbps'], 'eopkg': ['/var/cache/eopkg/packages'], 'portage': ['/var/cache/distfiles']}
    size = sum(dir_size(p) for p in caches.get(pm, []) if os.path.isdir(p))
    info(t('Paket-Cache: {0} MB', 'Package cache: {0} MB').format(num(size / 2**20)))
    if not S.args.dry:
        if pm == 'apt':
            run(['apt-get', 'clean'], env=apt_env())
        elif pm == 'dnf':
            run([dnf_cmd(), 'clean', 'packages'])
        elif pm in ('zypper', 'transactional'):
            run(['zypper', '--non-interactive', 'clean', '--all'])
        elif pm == 'apk':
            run(['apk', 'cache', 'clean'])
        elif pm == 'xbps':
            run(['xbps-remove', '-Oy'], show=True)
        elif pm == 'eopkg':
            run(['eopkg', 'dc'])
        elif pm == 'ostree':
            run(['rpm-ostree', 'cleanup', '-m'])
        elif pm == 'pacman':
            if which('paccache'):
                run(['paccache', '-rk2'], show=True)   # keeps the 2 newest versions of each package
            else:
                run(['pacman', '-Sc', '--noconfirm'], show=True)

    if which('journalctl') and systemd_running():
        sub(t('Systemprotokoll (Journal)', 'System log (journal)'))
        run(['journalctl', '--disk-usage'], show=True)
        if not S.args.dry:
            run(['journalctl', '--vacuum-time=4weeks'], show=False)
            info(t('Einträge älter als 4 Wochen gelöscht.', 'Entries older than 4 weeks deleted.'))

    if which('snap'):
        sub(t('Alte Snap-Versionen', 'Old Snap versions'))
        rc, o = run(['snap', 'list', '--all'])
        old = []
        for line in o.splitlines()[1:]:
            parts = line.split()
            if 'disabled' in line and len(parts) >= 3:
                old.append((parts[0], parts[2]))
        info(t('{0} alte Snap-Versionen.', '{0} old Snap versions.').format(len(old)))
        if not S.args.dry:
            for name, rev in old:
                run(['snap', 'remove', name, '--revision=' + rev], show=True)
    if which('flatpak'):
        sub(t('Unbenutzte Flatpak-Laufzeiten', 'Unused Flatpak runtimes'))
        if S.args.dry:
            skipped()
        else:
            run(['flatpak', 'uninstall', '--unused', '-y', '--noninteractive'], timeout=900, show=True)

    sub(t('Vorschaubilder und Papierkorb', 'Thumbnails and trash'))
    thumbs = os.path.join(S.home, '.cache', 'thumbnails')
    info(t('Vorschaubilder: {0} MB', 'Thumbnails: {0} MB').format(num(dir_size(thumbs) / 2**20)))
    if not S.args.dry and os.path.isdir(thumbs):
        clear_dir(thumbs)
    trash = os.path.join(S.home, '.local', 'share', 'Trash')
    tsize = dir_size(trash)
    info(t('Papierkorb: {0} MB', 'Trash: {0} MB').format(num(tsize / 2**20)))
    if not S.args.dry and tsize > 0 and ask(t('Papierkorb leeren? (Inhalt ist danach weg)', 'Empty the trash? (its contents will be gone)')):
        for p in ('files', 'info', 'expunged'):
            clear_dir(os.path.join(trash, p))
        ok(t('Papierkorb geleert.', 'Trash emptied.'))
    if S.args.dry:
        info(t('Nur anzeigen: nichts gelöscht.', 'Display only: nothing deleted.'))
    else:
        ok(t('Freier Platz auf /: {0} MB mehr.', 'Free space on /: {0} MB more.').format(num((free_bytes('/') - before) / 2**20)))


def process_names():
    names = []
    for p in glob.glob('/proc/[0-9]*/comm'):
        names.append(read(p).strip())
    return names


BROWSERS = [
    ('Mozilla Firefox', ('firefox', 'firefox-bin', 'firefox-esr'),
     ['.cache/mozilla/firefox/*/cache2', '.var/app/org.mozilla.firefox/cache/mozilla/firefox/*/cache2', 'snap/firefox/common/.cache/mozilla/firefox/*/cache2']),
    ('Google Chrome', ('chrome',), ['.cache/google-chrome/*/Cache', '.cache/google-chrome/*/Code Cache', '.var/app/com.google.Chrome/cache/google-chrome/*/Cache']),
    ('Chromium', ('chromium', 'chromium-browse'), ['.cache/chromium/*/Cache', '.cache/chromium/*/Code Cache', 'snap/chromium/common/.cache/chromium/*/Cache',
                                                   '.var/app/org.chromium.Chromium/cache/chromium/*/Cache']),
    ('Microsoft Edge', ('msedge',), ['.cache/microsoft-edge/*/Cache', '.cache/microsoft-edge/*/Code Cache', '.var/app/com.microsoft.Edge/cache/microsoft-edge/*/Cache']),
    ('Brave', ('brave',), ['.cache/BraveSoftware/Brave-Browser/*/Cache', '.cache/BraveSoftware/Brave-Browser/*/Code Cache',
                           '.var/app/com.brave.Browser/cache/BraveSoftware/Brave-Browser/*/Cache']),
    ('Vivaldi', ('vivaldi-bin', 'vivaldi'), ['.cache/vivaldi/*/Cache', '.cache/vivaldi/*/Code Cache']),
    ('LibreWolf', ('librewolf',), ['.cache/librewolf/*/cache2', '.var/app/io.gitlab.librewolf-community/cache/librewolf/*/cache2']),
]


def mod_browser():
    total, found = 0, 0
    for name, procs, patterns in BROWSERS:
        folders = [p for pat in patterns for p in glob.glob(os.path.join(S.home, pat)) if os.path.isdir(p)]
        if not folders:
            continue
        found += 1
        before = sum(dir_size(f) for f in folders)
        if S.args.dry:
            info(t('{0}: {1} MB Cache würden gelöscht.', '{0}: {1} MB of cache would be deleted.').format(name, num(before / 2**20)))
            total += before
            continue
        if any(p in procs for p in process_names()):
            if not ask(t('{0} läuft noch. Jetzt beenden? Offene Tabs kommen beim nächsten Start meist wieder.',
                         '{0} is still running. Close it now? Open tabs usually come back at the next start.').format(name)):
                info(t('{0}: übersprungen, weil er läuft.', '{0}: skipped because it is running.').format(name))
                continue
            for p in procs:
                run(['pkill', '-x', p])
            time.sleep(2)
        for f in folders:
            clear_dir(f)
        after = sum(dir_size(f) for f in folders)
        total += before - after
        ok(t('{0}: {1} MB Cache gelöscht.', '{0}: {1} MB of cache deleted.').format(name, num((before - after) / 2**20)))
    if not found:
        info(t('Kein Cache von Firefox, Chrome, Chromium, Edge, Brave, Vivaldi oder LibreWolf gefunden.', 'No cache of Firefox, Chrome, Chromium, Edge, Brave, Vivaldi or LibreWolf found.'))
        return
    if S.args.dry:
        info(t('Zusammen: {0} MB (Nur anzeigen, nichts gelöscht).', 'Total: {0} MB (display only, nothing deleted).').format(num(total / 2**20)))
    else:
        ok(t('Zusammen: {0} MB frei.', 'Total: {0} MB freed.').format(num(total / 2**20)))
    info(t('Gelöscht wird nur der Cache: Lesezeichen, Passwörter, Verlauf und Anmeldungen bleiben.',
           'Only the cache is deleted: bookmarks, passwords, history and logins stay.'))


def mod_archive():
    info(t('Aufbewahrung: Logs {0} Tage (die 3 neuesten bleiben). Ändern im Menü unter [E].',
           'Retention: logs {0} days (the 3 newest stay). Change it in the menu under [E].').format(S.cfg.get('log_days')))
    rows = []
    for label, p in ((t('Daten und Logs', 'Data and logs'), S.data), (t('Berichte', 'Reports'), report_dir())):
        files = sum(len(f) for _, _, f in os.walk(p)) if os.path.isdir(p) else 0
        rows.append((label, p, files, dir_size(p) / 2**20 if os.path.isdir(p) else 0))
    table(rows, [(t('Ordner', 'Folder'), lambda r: r[0]), (t('Pfad', 'Path'), lambda r: r[1]), (t('Dateien', 'Files'), lambda r: r[2]),
                 (t('Größe MB', 'Size MB'), lambda r: num(r[3]))])
    if S.args.dry:
        info(t('Nur anzeigen: nichts gelöscht.', 'Display only: nothing deleted.'))
        return
    prune_logs()


def mod_warnings():
    show_status(get_status())


def mod_export():
    try:
        base = write_report(get_status())
        ok(t('Bericht gespeichert: {0}.html (und .json)', 'Report saved: {0}.html (and .json)').format(base))
    except OSError as ex:
        note(t('Bericht nicht gespeichert: {0}', 'Report not saved: {0}').format(ex))


def mod_support():
    folder = report_dir()
    tmp = tempfile.mkdtemp(prefix='pcm-support_')
    try:
        info(t('Daten werden gesammelt (dauert etwa eine Minute) ...', 'Collecting data (takes about a minute) ...'))
        for p in sorted(glob.glob(os.path.join(log_dir(), 'pc-maintenance_*.log')), key=os.path.getmtime)[-5:]:
            shutil.copy(p, tmp)
        for p in (cfg_path(), hist_path()):
            if os.path.exists(p):
                shutil.copy(p, tmp)
        try:
            base = write_report(get_status())
            shutil.copy(base + '.html', tmp)
            shutil.copy(base + '.json', tmp)
        except OSError as ex:
            info(t('Statusbericht fehlt im Paket: {0}', 'Status report missing from the package: {0}').format(ex))
        pm = pkg_manager()
        cmds = {
            'system.txt': [['uname', '-a'], ['cat', '/etc/os-release'], ['uptime'], ['free', '-h'], ['df', '-hT'], ['lsblk', '-o', 'NAME,SIZE,TYPE,FSTYPE,MOUNTPOINT,MODEL']],
            'netzwerk.txt': [['ip', 'addr'], ['ip', 'route'], ['cat', '/etc/resolv.conf']],
            'dienste-fehlgeschlagen.txt': [['systemctl', '--failed', '--no-pager']],
            'fehlerereignisse.txt': [['journalctl', '-p', '3', '-S', '-7d', '--no-pager', '-q', '-n', '2000']] if which('journalctl') and systemd_running() else [['tail', '-n', '2000', '/var/log/messages']],
            'kernel-meldungen.txt': [['journalctl', '-k', '-b', '--no-pager', '-q', '-n', '2000']] if which('journalctl') and systemd_running() else [['dmesg']],
            'pakete.txt': [{'apt': ['dpkg', '-l'], 'dnf': ['rpm', '-qa'], 'zypper': ['rpm', '-qa'], 'pacman': ['pacman', '-Q'], 'apk': ['apk', 'info', '-v'],
                            'xbps': ['xbps-query', '-l'], 'eopkg': ['eopkg', 'li'], 'ostree': ['rpm-ostree', 'status'], 'transactional': ['rpm', '-qa'],
                            'nix': ['nixos-version'], 'portage': ['ls', '/var/db/pkg'],
                            'steamos': ['cat', '/etc/os-release']}.get(pm, ['true'])],
            'hardware.txt': [['lspci'], ['lsusb']],
        }
        for fname, lst in cmds.items():
            parts = []
            for c in lst:
                if which(c[0]):
                    rc, o = run(c, timeout=120)
                    parts.append('$ ' + ' '.join(c) + '\n' + o)
            with open(os.path.join(tmp, fname), 'w', encoding='utf-8') as f:
                f.write('\n'.join(parts))
        make_dir(folder)
        zpath = os.path.join(folder, 'Support_{0}_{1}.zip'.format(socket.gethostname(), dt.datetime.now().strftime('%Y-%m-%d_%H%M')))
        with zipfile.ZipFile(zpath, 'w', zipfile.ZIP_DEFLATED) as z:
            for fname in sorted(os.listdir(tmp)):
                z.write(os.path.join(tmp, fname), fname)
        own(zpath)
        ok(t('Support-Paket gespeichert: {0}', 'Support package saved: {0}').format(zpath))
        info(t('Enthält Computername, Benutzername, Paketliste und Netzwerkdaten. Nur an Personen weitergeben, denen du vertraust.',
               'Contains computer name, user name, package list and network data. Only share it with people you trust.'))
    except OSError as ex:
        note(t('Support-Paket nicht erstellt: {0}', 'Support package not created: {0}').format(ex))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def mod_drives():
    sub(t('Datenträger', 'Disks'))
    ds = disks()
    table(ds, [(t('Name', 'Name'), lambda d: d['Name']), (t('Modell', 'Model'), lambda d: d['Modell']), ('GB', lambda d: d['GB']),
               (t('Typ', 'Type'), lambda d: d['Typ']), (t('Anschluss', 'Bus'), lambda d: d['Anschluss']),
               (t('Zustand', 'Health'), lambda d: d['Zustand'] or '?'), (t('Temp. °C', 'Temp. °C'), lambda d: d['TempC']),
               (t('Betriebsstunden', 'Power-on hours'), lambda d: d.get('Betriebsstunden')), (t('Verschleiß %', 'Wear %'), lambda d: d['VerschleissProzent'])])
    if not which('smartctl'):
        info(t('Für Zustand und Temperatur der Datenträger das Paket "smartmontools" installieren.',
               'Install the package "smartmontools" to see disk health and temperature.'))
    for d in ds:
        if d['Zustand'] == 'FAILED':
            note(t('{0}: SMART meldet einen Fehler. Backup machen!', '{0}: SMART reports a failure. Make a backup!').format(d['Name']))
    sub(t('Belegung', 'Usage'))
    dr = drives()
    table(dr, [(t('Laufwerk', 'Drive'), lambda d: d['Laufwerk']), (t('Gerät', 'Device'), lambda d: d['Geraet']), (t('Dateisystem', 'File system'), lambda d: d['Dateisystem']),
               (t('Gesamt GB', 'Total GB'), lambda d: num(d['GesamtGB'])), (t('Frei GB', 'Free GB'), lambda d: num(d['FreiGB'])), (t('Frei %', 'Free %'), lambda d: num(d['FreiProzent']))])
    for d in dr:
        if d['FreiProzent'] < 10:
            note(t('{0} hat weniger als 10 % frei.', '{0} has less than 10 % free.').format(d['Laufwerk']))
    if any(d['Dateisystem'] == 'btrfs' for d in dr) and which('btrfs'):
        sub(t('Btrfs-Fehlerzähler', 'Btrfs error counters'))
        for d in dr:
            if d['Dateisystem'] == 'btrfs':
                rc, o = run(['btrfs', 'device', 'stats', d['Laufwerk']])
                bad = [l for l in o.splitlines() if l.strip() and not l.rstrip().endswith(' 0')]
                if bad:
                    note(t('{0}: Btrfs meldet Fehler: {1}', '{0}: Btrfs reports errors: {1}').format(d['Laufwerk'], '; '.join(bad[:4])))
                else:
                    ok(t('{0}: keine Btrfs-Fehler.', '{0}: no Btrfs errors.').format(d['Laufwerk']))
    sub(t('SSD optimieren (TRIM)', 'Optimize SSD (TRIM)'))
    if S.args.dry:
        skipped()
    elif which('fstrim'):
        rc = stream(['fstrim', '-av'])
        if rc not in (0, 32, 64):
            note(t('fstrim meldet Code {0}.', 'fstrim reports code {0}.').format(rc))
    info(t('Die Dateisysteme selbst prüft Linux beim Start (fsck), dafür ist kein Modul nötig.',
           'Linux checks the file systems itself at boot (fsck), no module needed for that.'))


def mod_largest():
    root = '/'
    info(t('Ordnergrößen auf {0} werden gemessen (kann einige Minuten dauern) ...', 'Measuring folder sizes on {0} (can take a few minutes) ...').format(root))
    try:
        rdev = os.lstat(root).st_dev
    except OSError:
        return
    lvl1, lvl2 = [], []
    for e in sorted(os.scandir(root), key=lambda x: x.name):
        try:
            st = e.stat(follow_symlinks=False)
        except OSError:
            continue
        if e.is_symlink() or st.st_dev != rdev:
            continue
        if not e.is_dir(follow_symlinks=False):
            if st.st_size >= 100 * 2**20:   # e.g. swapfile
                lvl1.append((e.path, st.st_size))
            continue
        total = 0
        try:
            children = list(os.scandir(e.path))
        except OSError:
            children = []
        for c in children:
            try:
                cst = c.stat(follow_symlinks=False)
            except OSError:
                continue
            if c.is_symlink() or cst.st_dev != rdev:
                continue
            if c.is_dir(follow_symlinks=False):
                g = dir_size(c.path)
                lvl2.append((c.path, g))
                total += g
            else:
                total += cst.st_blocks * 512
        lvl1.append((e.path, total))
    cols = [(t('Ordner', 'Folder'), lambda r: r[0]), ('GB', lambda r: num(r[1] / 2**30, 2))]
    sub(t('Größte Einträge auf {0}', 'Largest entries on {0}').format(root))
    table(sorted(lvl1, key=lambda r: -r[1])[:10], cols)
    sub(t('Größte Unterordner', 'Largest subfolders'))
    table(sorted(lvl2, key=lambda r: -r[1])[:15], cols)
    info(t('Nur Anzeige, hier wird nichts gelöscht. Andere Laufwerke (z. B. /home auf eigener Partition) werden nicht mitgezählt.',
           'Display only, nothing is deleted here. Other drives (e.g. /home on its own partition) are not counted.'))
    if os.path.isdir('/home') and os.lstat('/home').st_dev != rdev:
        home_total = dir_size(S.home)
        info(t('Dein Benutzerordner {0}: {1} GB', 'Your home folder {0}: {1} GB').format(S.home, num(home_total / 2**30, 2)))


def mod_network():
    if which('ip'):
        rc, o = run(['ip', '-br', 'addr'])
        if rc != 0:   # BusyBox ip (Alpine) knows no -br
            rc, o = run(['ip', '-o', '-4', 'addr'])
            o = '\n'.join(' '.join(l.split()[1:4]) for l in o.splitlines())
        for line in o.splitlines():
            _w('     ' + line)
    if which('ping'):
        rc, _ = run(['ping', '-c', '2', '-W', '3', '1.1.1.1'], timeout=20)
        if rc == 0:
            ok(t('Internet erreichbar (1.1.1.1).', 'Internet reachable (1.1.1.1).'))
        else:
            note(t('Keine Verbindung zu 1.1.1.1.', 'No connection to 1.1.1.1.'))
    try:
        socket.getaddrinfo('debian.org', 443)
        ok(t('DNS-Auflösung funktioniert.', 'DNS resolution works.'))
    except OSError:
        note(t('DNS-Auflösung fehlgeschlagen.', 'DNS resolution failed.'))
    if S.args.dry:
        return
    if which('resolvectl'):
        rc, _ = run(['resolvectl', 'flush-caches'])
        if rc == 0:
            ok(t('DNS-Cache geleert.', 'DNS cache cleared.'))
    if which('nmcli') and ask(t('NetworkManager neu starten? (Verbindung ist kurz weg)', 'Restart NetworkManager? (connection drops briefly)')):
        rc, _ = run(['systemctl', 'restart', 'NetworkManager'])
        if rc == 0:
            ok(t('NetworkManager neu gestartet.', 'NetworkManager restarted.'))
        else:
            note(t('NetworkManager-Neustart meldet Code {0}.', 'NetworkManager restart reports code {0}.').format(rc))


def mod_report():
    m = meminfo()
    up = uptime_days()
    info(t('System:        {0}', 'System:        {0}').format(os_name()))
    info(t('Kernel:        {0}', 'Kernel:        {0}').format(platform.release()))
    info(t('Laufzeit:      {0} Tage seit dem letzten Start', 'Uptime:        {0} days since last start').format(num(up)))
    if m.get('MemTotal'):
        info(t('RAM:           {0} GB verfügbar von {1} GB', 'RAM:           {0} GB available of {1} GB').format(
            num(m.get('MemAvailable', 0) / 2**30), num(m['MemTotal'] / 2**30)))
    if m.get('SwapTotal'):
        info(t('Auslagerung:   {0} GB belegt von {1} GB', 'Swap:          {0} GB used of {1} GB').format(
            num((m['SwapTotal'] - m.get('SwapFree', 0)) / 2**30), num(m['SwapTotal'] / 2**30)))
    try:
        info(t('Last (1/5/15 min): {0}  bei {1} Kernen', 'Load (1/5/15 min): {0}  on {1} cores').format(
            ' '.join(read('/proc/loadavg').split()[:3]), os.cpu_count()))
    except Exception:
        pass
    sub(t('Fehlgeschlagene Systemdienste', 'Failed system services'))
    fu = failed_units()
    if fu:
        for u in fu:
            note(t('{0} ist fehlgeschlagen (Details: systemctl status {0}).', '{0} has failed (details: systemctl status {0}).').format(u))
    else:
        ok(t('Keine fehlgeschlagenen Dienste.', 'No failed services.'))
    journal = which('journalctl') and systemd_running()
    sub(t('Abstürze und Hardwarefehler (30 Tage)', 'Crashes and hardware errors (30 days)') if journal else t('Abstürze und Hardwarefehler (seit dem Start)', 'Crashes and hardware errors (since boot)'))
    if journal:
        rc, o = run(['journalctl', '-k', '-S', '-30d', '--no-pager', '-q', '-o', 'cat'], timeout=120)
    else:
        rc, o = run(['dmesg'], timeout=60)
    oom = len(re.findall(r'Out of memory', o))
    hw = len(re.findall(r'Hardware Error|mce: \[Hardware|EDAC .* error', o))
    if oom:
        note(t('{0}x Speicher voll (OOM): Programme wurden beendet. Mehr RAM oder weniger gleichzeitig öffnen.',
               '{0}x out of memory (OOM): programs were killed. More RAM or fewer programs at once.').format(oom))
    if hw:
        note(t('{0} Hardwarefehler-Meldungen (CPU/RAM/PCIe). Bei gebrauchter Hardware ernst nehmen.',
               '{0} hardware error messages (CPU/RAM/PCIe). Take them seriously on used hardware.').format(hw))
    if which('coredumpctl'):
        rc, o2 = run(['coredumpctl', 'list', '--since=-30d', '--no-legend', '--no-pager'], timeout=60)
        n = len([l for l in o2.splitlines() if l.strip()]) if rc == 0 else 0
        if n:
            info(t('{0} Programmabstürze (coredumpctl list zeigt Details).', '{0} program crashes (coredumpctl list shows details).').format(n))
    if not oom and not hw:
        ok(t('Keine Speicher- oder Hardwarefehler im Kernel-Protokoll.', 'No memory or hardware errors in the kernel log.'))
    if not journal:
        info(t('Ohne systemd-Journal: Fehlermeldungen stehen meist in /var/log/messages (im Support-Paket enthalten).',
               'Without the systemd journal: error messages are usually in /var/log/messages (included in the support package).'))
        return
    sub(t('Fehlermeldungen der letzten 7 Tage', 'Error messages of the last 7 days'))
    rc, o = run(['journalctl', '-p', '3', '-S', '-7d', '--no-pager', '-q', '-o', 'json', '-n', '5000'], timeout=120)
    counts = {}
    for line in o.splitlines():
        try:
            j = json.loads(line)
        except ValueError:
            continue
        k = j.get('SYSLOG_IDENTIFIER') or j.get('_COMM') or '?'
        counts[k] = counts.get(k, 0) + 1
    if not counts:
        ok(t('Keine Fehlermeldungen.', 'No error messages.'))
        return
    info(t('{0} Meldungen, häufigste Quellen:', '{0} messages, most frequent sources:').format(sum(counts.values())))
    table(sorted(counts.items(), key=lambda x: -x[1])[:8], [(t('Anzahl', 'Count'), lambda r: r[1]), (t('Quelle', 'Source'), lambda r: r[0])])


def owner_package(path):
    pm = pkg_manager()
    if pm == 'apt':
        rc, o = run(['dpkg', '-S', path])
        if rc != 0 and path.startswith('/usr/'):
            rc, o = run(['dpkg', '-S', path[4:]])   # merged /usr: files may be registered as /bin/...
        return o.split(':')[0].strip() if rc == 0 else None          # "paket: /pfad"
    if path.startswith(('/nix/store/', '/run/current-system/')):
        return 'nix'
    if pm in ('dnf', 'zypper', 'ostree', 'transactional'):
        rc, o = run(['rpm', '-qf', path])
        return o.strip().splitlines()[0] if rc == 0 and o.strip() else None
    if pm == 'pacman':
        rc, o = run(['pacman', '-Qo', path])
        m = re.search(r'is owned by (\S+)', o)
        return m.group(1) if rc == 0 and m else None
    if pm == 'apk':
        rc, o = run(['apk', 'info', '--who-owns', path])
        m = re.search(r'is owned by (\S+)', o)
        return m.group(1) if m else None
    if pm == 'xbps':
        rc, o = run(['xbps-query', '-o', path])
        return o.split(':')[0].strip() if rc == 0 and o.strip() else None
    if pm == 'eopkg':
        rc, o = run(['eopkg', 'sf', path])
        m = re.search(r'Package (\S+) has file', o)
        return m.group(1) if m else None
    return None


def mod_autostart():
    sub(t('Programme beim Anmelden (Autostart-Ordner)', 'Programs at login (autostart folders)'))
    rows = []
    for folder in ('/etc/xdg/autostart', os.path.join(S.home, '.config', 'autostart')):
        for f in sorted(glob.glob(os.path.join(folder, '*.desktop'))):
            entry = {}
            for line in read(f).splitlines():
                if line.startswith('[') and entry:
                    break
                if '=' in line:
                    k, v = line.split('=', 1)
                    entry.setdefault(k.strip(), v.strip())
            if entry.get('Hidden', '').lower() == 'true' or entry.get('X-GNOME-Autostart-enabled', '').lower() == 'false':
                continue
            exe = None
            try:
                parts = [p for p in shlex.split(entry.get('Exec', '')) if p != 'env' and not re.match(r'^\w+=', p)]
                exe = parts[0] if parts else None
            except ValueError:
                pass
            path = exe if exe and exe.startswith('/') else (which(exe) if exe else None)
            if not exe:
                light, status = 'Grau', t('unbekannt', 'unknown')
            elif not path or not os.path.exists(path):
                light, status = 'Rot', t('Programm fehlt', 'program missing')
            elif '/flatpak/' in path or exe == 'flatpak':
                light, status = 'Gruen', 'Flatpak'
            else:
                pkg = owner_package(os.path.realpath(path)) or owner_package(path)
                light, status = ('Gruen', t('aus Paket {0}', 'from package {0}').format(pkg)) if pkg else ('Gelb', t('nicht aus einem Paket', 'not from a package'))
            rows.append({'Name': entry.get('Name', os.path.basename(f)), 'Datei': f, 'Programm': path or exe, 'Status': status, 'Ampel': light})
    order = {'Rot': 0, 'Gelb': 1, 'Grau': 2, 'Gruen': 3}
    rows.sort(key=lambda r: (order[r['Ampel']], r['Name']))
    table(rows, [(t('Name', 'Name'), lambda r: r['Name']), (t('Status', 'Status'), lambda r: r['Status']), (t('Programm', 'Program'), lambda r: r['Programm'])])
    for r in rows:
        if r['Ampel'] == 'Rot':
            note(t('Autostart "{0}": Programm fehlt. Eintrag {1} löschen oder in den Systemeinstellungen abschalten.',
                   'Startup "{0}": program missing. Delete the entry {1} or turn it off in the system settings.').format(r['Name'], r['Datei']))
    yellow = [r for r in rows if r['Ampel'] == 'Gelb']
    if yellow:
        info(t('{0} Einträge stammen aus keinem Paket (z. B. selbst installiert). Das ist nicht automatisch schlimm, unbekannte Einträge aber prüfen.',
               '{0} entries do not come from a package (e.g. installed by hand). That is not bad by itself, but check entries you do not know.').format(len(yellow)))
    if not rows:
        info(t('Keine Autostart-Einträge gefunden.', 'No startup entries found.'))
    sub(t('Systemdienste', 'System services'))
    if systemd_running() or not (which('rc-update') or os.path.isdir('/var/service')):
        rc, o = run(['systemctl', 'list-unit-files', '--state=enabled', '--type=service', '--no-legend', '--no-pager'])
        enabled = [l.split()[0] for l in o.splitlines() if l.strip()]
    elif which('rc-update'):   # OpenRC (Alpine, Gentoo, Artix)
        rc, o = run(['rc-update', 'show', 'default'])
        enabled = [l.split('|')[0].strip() for l in o.splitlines() if '|' in l]
    else:                      # runit (Void)
        enabled = sorted(os.listdir('/var/service'))
    if enabled:
        info(t('{0} Dienste starten automatisch: {1}', '{0} services start automatically: {1}').format(len(enabled), ', '.join(enabled)))
    fu = failed_units()
    for u in fu:
        note(t('{0} ist fehlgeschlagen (Details: systemctl status {0}).', '{0} has failed (details: systemctl status {0}).').format(u))
    if not fu and systemd_running():
        ok(t('Keine fehlgeschlagenen Dienste.', 'No failed services.'))
    info(t('Nur Anzeige, hier wird nichts geändert.', 'Display only, nothing is changed here.'))


def mod_inventory():
    dmi = lambda n: read('/sys/class/dmi/id/' + n).strip() or '-'
    sub(t('Gerät, Mainboard und BIOS', 'Device, mainboard and BIOS'))
    info(t('Gerät:     {0} {1}', 'Device:    {0} {1}').format(dmi('sys_vendor'), dmi('product_name')))
    info(t('Mainboard: {0} {1}', 'Mainboard: {0} {1}').format(dmi('board_vendor'), dmi('board_name')))
    info(t('BIOS:      {0}, Version {1}, Datum {2}', 'BIOS:      {0}, version {1}, date {2}').format(dmi('bios_vendor'), dmi('bios_version'), dmi('bios_date')))
    info(t('Firmware:  {0}', 'Firmware:  {0}').format('UEFI' if os.path.isdir('/sys/firmware/efi') else t('Legacy-BIOS', 'legacy BIOS')))
    sub(t('Prozessor', 'Processor'))
    cpu = read('/proc/cpuinfo')
    model = re.search(r'^model name\s*:\s*(.+)$', cpu, re.M)
    cores = len(set(re.findall(r'^core id\s*:\s*(\d+)', cpu, re.M))) or None
    info('CPU: {0}'.format(model.group(1).strip() if model else platform.machine()))
    info(t('Kerne: {0}, Threads: {1}', 'Cores: {0}, threads: {1}').format(cores or '?', os.cpu_count()))
    sub(t('Arbeitsspeicher', 'Memory'))
    m = meminfo()
    info(t('Gesamt: {0} GB', 'Total: {0} GB').format(num(m.get('MemTotal', 0) / 2**30)))
    if which('dmidecode'):
        rc, o = run(['dmidecode', '-t', 'memory'])
        sticks = []
        for block in o.split('\n\n'):
            if 'Memory Device' not in block:
                continue
            g = lambda k: (re.search(r'^\s*' + k + r':\s*(.+)$', block, re.M) or [None, ''])[1].strip()
            if not g('Size') or 'No Module' in g('Size'):
                continue
            sticks.append({'Slot': g('Locator'), 'Size': g('Size'), 'Type': g('Type'), 'Speed': g('Speed'), 'Configured': g('Configured Memory Speed'),
                           'Maker': g('Manufacturer'), 'Part': g('Part Number')})
        table(sticks, [('Slot', lambda s: s['Slot']), (t('Größe', 'Size'), lambda s: s['Size']), (t('Typ', 'Type'), lambda s: s['Type']),
                       (t('Nenntakt', 'Rated speed'), lambda s: s['Speed']), (t('Aktuell', 'Current'), lambda s: s['Configured']),
                       (t('Hersteller', 'Maker'), lambda s: s['Maker']), (t('Teilenummer', 'Part number'), lambda s: s['Part'])])
    else:
        info(t('Details zu den RAM-Riegeln: Paket "dmidecode" installieren.', 'RAM stick details: install the package "dmidecode".'))
    sub(t('Grafik', 'Graphics'))
    if which('lspci'):
        rc, o = run(['lspci'])
        for l in o.splitlines():
            if re.search(r'VGA|3D controller|Display controller', l):
                info(l.split(': ', 1)[-1])
    else:
        info(t('lspci fehlt (Paket "pciutils").', 'lspci missing (package "pciutils").'))
    sub(t('Datenträger', 'Disks'))
    table(disks(smart=False), [(t('Name', 'Name'), lambda d: d['Name']), (t('Modell', 'Model'), lambda d: d['Modell']), ('GB', lambda d: d['GB']),
                               (t('Typ', 'Type'), lambda d: d['Typ']), (t('Anschluss', 'Bus'), lambda d: d['Anschluss'])])
    sub(t('Sicherheit (TPM, Secure Boot)', 'Security (TPM, Secure Boot)'))
    for z in security_rows():
        if z['Bereich'] in ('TPM', 'Secure Boot'):
            info('{0}: {1}'.format(z['Bereich'], z['Detail']))


def mod_battery():
    bats = [p for p in glob.glob('/sys/class/power_supply/*')
            if read(os.path.join(p, 'type')).strip() == 'Battery' and read(os.path.join(p, 'scope')).strip() != 'Device']
    if not bats:
        info(t('Kein Akku gefunden (z. B. Desktop-PC), nichts zu tun.', 'No battery found (e.g. desktop PC), nothing to do.'))
        return
    for p in bats:
        name = os.path.basename(p)
        val = lambda n: read(os.path.join(p, n)).strip()
        design, full = val('energy_full_design') or val('charge_full_design'), val('energy_full') or val('charge_full')
        unit = 'Wh' if val('energy_full_design') else 'Ah'
        info(t('{0}: {1} {2}, Status {3}, Ladestand {4} %', '{0}: {1} {2}, status {3}, charge {4} %').format(
            name, val('manufacturer'), val('model_name'), val('status'), val('capacity')))
        try:
            d, f = int(design), int(full)
        except ValueError:
            info(t('Kapazität wird vom Gerät nicht gemeldet.', 'The device does not report its capacity.'))
            continue
        if d <= 0:
            info(t('Nennkapazität wird vom Gerät nicht gemeldet.', 'The device does not report the design capacity.'))
            continue
        pct = round(100.0 * f / d)
        info(t('Nennkapazität {0} {2}, voll geladen jetzt {1} {2} = {3} %', 'Design capacity {0} {2}, full charge now {1} {2} = {3} %').format(
            num(d / 1e6), num(f / 1e6), unit, pct))
        if pct < 60:
            note(t('Der Akku hat deutlich nachgelassen (unter 60 %). Ein Austausch lohnt sich wahrscheinlich.',
                   'The battery has worn down a lot (below 60 %). A replacement is probably worth it.'))
        elif pct < 80:
            info(t('Der Akku hat etwas nachgelassen (unter 80 %). Nach einigen Jahren ist das normal.',
                   'The battery has worn down a little (below 80 %). That is normal after a few years.'))
        else:
            ok(t('Die Akku-Kapazität ist gut.', 'The battery capacity is good.'))
        if val('cycle_count') and val('cycle_count') != '0':
            info(t('Ladezyklen: {0}', 'Charge cycles: {0}').format(val('cycle_count')))


def mod_memtest():
    entries = glob.glob('/boot/memtest*') + glob.glob('/boot/efi/**/memtest*', recursive=True)
    if entries:
        ok(t('Memtest86+ ist installiert ({0}).', 'Memtest86+ is installed ({0}).').format(', '.join(entries[:3])))
        info(t('Starten: beim Einschalten das Startmenü (GRUB) öffnen (Umschalt- oder Esc-Taste halten) und "Memtest86+" wählen. Der Test läuft, bis du ihn beendest; ein Durchlauf dauert etwa 30 bis 60 Minuten.',
               'Start: open the boot menu (GRUB) when switching on (hold Shift or Esc) and choose "Memtest86+". The test runs until you stop it; one pass takes about 30 to 60 minutes.'))
    else:
        info(t('Memtest86+ ist nicht installiert. Gründlichster Test: Paket "memtest86+" installieren, dann erscheint er im Startmenü (GRUB).',
               'Memtest86+ is not installed. Most thorough test: install the package "memtest86+", then it appears in the boot menu (GRUB).'))
    if not which('memtester'):
        info(t('Kurztest ohne Neustart: Paket "memtester" installieren und dieses Modul erneut starten.',
               'Quick test without restart: install the package "memtester" and run this module again.'))
        return
    if S.args.dry:
        skipped()
        return
    if ask(t('Kurztest jetzt mit memtester (512 MB, 1 Durchlauf, einige Minuten)?', 'Quick test now with memtester (512 MB, 1 pass, a few minutes)?')):
        rc = stream(['memtester', '512M', '1'])
        if rc == 0:
            ok(t('memtester: keine Fehler gefunden.', 'memtester: no errors found.'))
        else:
            note(t('memtester meldet Code {0}. Bei Fehlern mit Memtest86+ gründlich nachprüfen.', 'memtester reports code {0}. If there are errors, check thoroughly with Memtest86+.').format(rc))


def boot_entries():
    """UEFI boot entries other than the running system: [(number, name)]."""
    if not (os.path.isdir('/sys/firmware/efi') and which('efibootmgr')):
        return []
    rc, o = run(['efibootmgr'], errors=False)
    cur = re.search(r'^BootCurrent:\s*([0-9A-Fa-f]{4})', o, re.M)
    res = []
    for m in re.finditer(r'^Boot([0-9A-Fa-f]{4})\*?\s+([^\t\n]+)', o, re.M):
        num, name = m.group(1), m.group(2).strip()
        name = re.split(r'\s+(?:HD|PciRoot|VenHw|BBS|FvVol|MAC|Uri)\(', name)[0].strip()
        if (cur and num == cur.group(1)) or re.search(r'USB|PXE|Network|Netzwerk|EFI Shell|UEFI OS', name, re.I):
            continue
        res.append((num, name))
    return res


def mod_bootoptions():
    efi = os.path.isdir('/sys/firmware/efi')
    others = boot_entries()
    _w(t('  [1] UEFI/BIOS-Einstellungen beim nächsten Start öffnen', '  [1] Open the UEFI/BIOS settings at the next start') + ('' if efi else t(' (nicht verfügbar, kein UEFI)', ' (not available, no UEFI)')))
    _w(t('  [2] Normal neu starten', '  [2] Restart normally'))
    if others:
        _w(t('  [3] Einmalig in ein anderes System neu starten (z. B. Windows auf der anderen SSD)', '  [3] Restart once into another system (e.g. Windows on the other SSD)'))
    _w(t('  [0] Zurück', '  [0] Back'))
    if any('windows' in n.lower() for _, n in others):
        info(t('Dual-Boot mit Windows: Geht die Uhr nach dem Wechsel eine Stunde falsch, in Windows als Administrator einmal ausführen: '
               'reg add HKLM\\SYSTEM\\CurrentControlSet\\Control\\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f',
               'Dual boot with Windows: if the clock is an hour off after switching, run once in Windows as administrator: '
               'reg add HKLM\\SYSTEM\\CurrentControlSet\\Control\\TimeZoneInformation /v RealTimeIsUniversal /t REG_DWORD /d 1 /f'))
    a = prompt(t('Auswahl:', 'Choice:')).strip()
    if a == '3' and others:
        for i, (num, name) in enumerate(others, 1):
            _w('  [{0}] {1}'.format(i, name))
        b = prompt(t('Welches System? (Nummer, Enter = abbrechen)', 'Which system? (number, Enter = cancel)')).strip()
        if b.isdigit() and 1 <= int(b) <= len(others):
            num, name = others[int(b) - 1]
            if ask(t('Jetzt einmalig in "{0}" neu starten? Danach startet wieder das gewohnte System.', 'Restart once into "{0}" now? Afterwards the usual system starts again.').format(name)):
                rc, o = run(['efibootmgr', '--bootnext', num])
                if rc != 0:
                    note(t('efibootmgr meldet Code {0}: {1}', 'efibootmgr reports code {0}: {1}').format(rc, o.strip()[-200:]))
                    return
                close_log()
                subprocess.call(['systemctl', 'reboot'])
        return
    if a == '1' and efi:
        if ask(t('Jetzt neu starten und die UEFI/BIOS-Einstellungen öffnen?', 'Restart now and open the UEFI/BIOS settings?')):
            close_log()
            subprocess.call(['systemctl', 'reboot', '--firmware-setup'])
    elif a == '2':
        if ask(t('Jetzt neu starten?', 'Restart now?')):
            close_log()
            subprocess.call(['systemctl', 'reboot'])


# Id, name (de, en), description (de, en), standard run, interactive only, function
MODULES = [
    ('Snapshot', ('Snapshot', 'Snapshot'), ('Timeshift/Snapper-Snapshot vor Änderungen', 'Timeshift/Snapper snapshot before changes'), True, False, mod_snapshot),
    ('Updates', ('Systemupdates', 'System updates'), ('Alle Pakete aktualisieren (Paketsystem der Distribution)', 'Update all packages (package system of the distribution)'), True, False, mod_updates),
    ('Apps', ('Apps (Flatpak/Snap)', 'Apps (Flatpak/Snap)'), ('Flatpak- und Snap-Apps aktualisieren', 'Update Flatpak and Snap apps'), True, False, mod_apps),
    ('Firmware', ('Firmware-Updates', 'Firmware updates'), ('BIOS/Geräte-Firmware über fwupd (nur nach Rückfrage)', 'BIOS/device firmware via fwupd (only after asking)'), True, False, mod_firmware),
    ('Pakete', ('Alte Pakete und Kernel', 'Old packages and kernels'), ('Überflüssige Pakete und alte Kernel entfernen', 'Remove unneeded packages and old kernels'), True, False, mod_packages),
    ('Treiber', ('Treiber und Firmware', 'Drivers and firmware'), ('Geräte ohne Treiber, fehlende Firmware, DKMS, Reste alter Kernel', 'Devices without driver, missing firmware, DKMS, leftovers of old kernels'), True, False, mod_drivers),
    ('TreiberInventur', ('Treiber-Inventur', 'Driver inventory'), ('Geräte, Module, DKMS als Bericht (nur Anzeige)', 'Devices, modules, DKMS as a report (display only)'), False, False, mod_driver_inventory),
    ('Reparatur', ('Paketverwaltung reparieren', 'Repair package management'), ('Halbe Installationen, Sperren, Cache', 'Half installs, locks, cache'), False, True, mod_repair),
    ('Virenscan', ('Virenscan (ClamAV)', 'Virus scan (ClamAV)'), ('Signaturen + Downloads und /tmp prüfen', 'Signatures + scan Downloads and /tmp'), False, False, mod_virus),
    ('Sicherheit', ('Sicherheits-Check', 'Security check'), ('Firewall, Secure Boot, Verschlüsselung, Updates, SSH', 'Firewall, Secure Boot, encryption, updates, SSH'), True, False, mod_security),
    ('Aufraeumen', ('Aufräumen', 'Clean up'), ('Paket-Cache, Journal, alte Snaps, Vorschaubilder, Papierkorb', 'Package cache, journal, old snaps, thumbnails, trash'), False, False, mod_cleanup),
    ('Browser', ('Browser-Cache', 'Browser cache'), ('Cache von Firefox, Chrome, Chromium, Edge, Brave, Vivaldi, LibreWolf', 'Cache of Firefox, Chrome, Chromium, Edge, Brave, Vivaldi, LibreWolf'), False, False, mod_browser),
    ('Archiv', ('Archiv-Pflege', 'Archive'), ('Alte Logs löschen', 'Delete old logs'), False, False, mod_archive),
    ('Warnungen', ('Warnungen', 'Warnings'), ('Speicher, Datenträger, Neustart, Dienste, Wartungs-Alter', 'Space, disks, restart, services, maintenance age'), True, False, mod_warnings),
    ('Export', ('Bericht exportieren', 'Export report'), ('Status als HTML + JSON speichern', 'Save status as HTML + JSON'), False, False, mod_export),
    ('Supportpaket', ('Support-Paket', 'Support package'), ('Logs, Bericht, Systemdaten als ZIP für Helfer', 'Logs, report, system data as ZIP for helpers'), False, False, mod_support),
    ('Integritaet', ('Systemdateien prüfen', 'Check system files'), ('Installierte Dateien gegen Paket-Prüfsummen', 'Installed files against package checksums'), False, False, mod_integrity),
    ('Laufwerke', ('Laufwerke', 'Drives'), ('SMART, Belegung, Btrfs-Fehler, TRIM', 'SMART, usage, Btrfs errors, TRIM'), False, False, mod_drives),
    ('GrosseOrdner', ('Größte Ordner', 'Largest folders'), ('Was belegt das Systemlaufwerk? (nur Anzeige)', 'What fills the system drive? (display only)'), False, False, mod_largest),
    ('Netzwerk', ('Netzwerk', 'Network'), ('Verbindung, DNS, optional NetworkManager neu', 'Connection, DNS, optional NetworkManager restart'), False, False, mod_network),
    ('Bericht', ('Systembericht', 'System report'), ('RAM, Last, Dienste, Abstürze, Fehler', 'RAM, load, services, crashes, errors'), False, False, mod_report),
    ('Autostart', ('Autostart prüfen', 'Check startup'), ('Autostart-Einträge und Systemdienste', 'Startup entries and system services'), False, False, mod_autostart),
    ('Inventar', ('Hardware-Inventar', 'Hardware inventory'), ('Gerät, BIOS, CPU, RAM-Riegel, GPU, Datenträger', 'Device, BIOS, CPU, RAM sticks, GPU, disks'), False, False, mod_inventory),
    ('Akku', ('Akku-Bericht', 'Battery report'), ('Akku-Zustand (Laptops)', 'Battery health (laptops)'), False, False, mod_battery),
    ('Speichertest', ('Speichertest', 'Memory test'), ('Memtest86+ / memtester', 'Memtest86+ / memtester'), False, True, mod_memtest),
    ('Startoptionen', ('Neustart-Optionen', 'Restart options'), ('UEFI/BIOS, Neustart, anderes System', 'UEFI/BIOS, restart, other system'), False, True, mod_bootoptions),
]


def mname(m): return t(*m[1])
def mdesc(m): return t(*m[2])


# ---------------------------------------------------------------
# Flow: selection, menu, summary
# ---------------------------------------------------------------
def resolve(tokens):
    ids = []
    for tok in tokens:
        for x in re.split(r'[,;\s]+', tok):
            if not x:
                continue
            if x.lower() == 'standard':
                ids += [m[0] for m in MODULES if m[3]]
            elif x.lower() in ('komplett', 'all', 'complete'):
                ids += [m[0] for m in MODULES if not m[4]]
            else:
                hit = [m[0] for m in MODULES if m[0].lower() == x.lower()]
                if hit:
                    ids += hit
                else:
                    note(t('Unbekanntes Modul: {0}', 'Unknown module: {0}').format(x))
    seen = []
    for i in ids:
        if i not in seen:
            seen.append(i)
    return seen


def header():
    _w('PC Maintenance (Linux) ' + VERSION, '1')
    free = free_bytes('/') / 2**30
    _w(t('  {0}  |  {1}  |  Kernel {2}  |  Laufzeit {3} Tage  |  /: {4} GB frei', '  {0}  |  {1}  |  kernel {2}  |  uptime {3} days  |  /: {4} GB free').format(
        socket.gethostname(), os_name(), platform.release(), num(uptime_days()), num(free, 0)), '90')
    _w(t('  Letzter Lauf: {0}', '  Last run: {0}').format(last_run_text()), '90')
    _w(t('  Sprache: Deutsch (ändern unter [E])', '  Language: English (change under [E])'), '90')
    if S.cfg.get('update_available') and is_newer(S.cfg['update_available'], VERSION):
        _w(t('  Neue Version {0} verfügbar: [U] Update', '  New version {0} available: [U] update').format(S.cfg['update_available']), '33')


def show_info():
    if LANG == 'en':
        lines = ['PC Maintenance (Linux) - how it works', '',
                 '  What it does',
                 '    Checks and maintains Linux in separate modules: snapshot, system updates (apt, dnf, zypper, pacman, apk,',
                 '    xbps, eopkg, rpm-ostree, transactional-update, SteamOS), Flatpak/Snap, firmware, old kernels, drivers, virus scan,',
                 '    security check, cleanup, browser cache, system files, drives, largest folders, network, reports,',
                 '    startup check, hardware inventory, battery, memory test and restart options.',
                 '    Each run is saved in a history; the summary compares it with the previous run.', '',
                 '  How to use it',
                 '    1. Enter the module numbers in the menu, e.g. 2,9,13 - or S for the standard run (modules marked with *).',
                 '    2. The modules run one after another; at the end you get a summary.',
                 '    3. Nothing is restarted without asking you first.', '',
                 '  Good to know',
                 '    - Just looking: start with  sh start-pc-maintenance.sh --dry-run  (checks only, changes nothing).',
                 '    - Data and logs: ~/.local/share/pc-maintenance   Reports: Documents/PC-Maintenance-Reports',
                 '    - Other Linux PCs over SSH (read only):  sh start-pc-maintenance.sh --remote user@pc2',
                 '    - [U] looks for a new version on GitHub and installs it (the old file stays as pc_maintenance.py.bak).',
                 '    - [E] Settings: language, log retention, report folder, update check.   [H] shows this page again.']
    else:
        lines = ['PC Maintenance (Linux) - so funktioniert es', '',
                 '  Was es macht',
                 '    Prüft und pflegt Linux in einzelnen Modulen: Snapshot, Systemupdates (apt, dnf, zypper, pacman, apk,',
                 '    xbps, eopkg, rpm-ostree, transactional-update, SteamOS), Flatpak/Snap, Firmware, alte Kernel, Treiber, Virenscan,',
                 '    Sicherheits-Check, Aufräumen, Browser-Cache, Systemdateien, Laufwerke, größte Ordner, Netzwerk, Berichte,',
                 '    Autostart-Prüfung, Hardware-Inventar, Akku, Speichertest und Neustart-Optionen.',
                 '    Jeder Lauf wird im Verlauf gespeichert; die Zusammenfassung vergleicht mit dem letzten Lauf.', '',
                 '  So benutzt du es',
                 '    1. Im Menü die Nummern der Module eingeben, z. B. 2,9,13 - oder S für den Standardlauf (mit * markiert).',
                 '    2. Die Module laufen nacheinander durch, am Ende kommt eine Zusammenfassung.',
                 '    3. Neu gestartet wird nie, ohne vorher zu fragen.', '',
                 '  Gut zu wissen',
                 '    - Nur schauen: mit  sh start-pc-maintenance.sh --dry-run  starten (prüft nur, ändert nichts).',
                 '    - Daten und Protokolle: ~/.local/share/pc-maintenance   Berichte: Dokumente/PC-Maintenance-Reports',
                 '    - Andere Linux-PCs per SSH abfragen (nur lesen):  sh start-pc-maintenance.sh --remote benutzer@pc2',
                 '    - [U] sucht auf GitHub nach einer neuen Version und installiert sie (die alte Datei bleibt als pc_maintenance.py.bak).',
                 '    - [E] Einstellungen: Sprache, Aufbewahrung der Logs, Berichtsordner, Update-Prüfung.   [H] zeigt diese Seite wieder an.']
    print('\033[2J\033[H' if S.color else '', end='')
    _w(lines[0], '1')
    for line in lines[1:]:
        _w(line)
    _w('')
    prompt(t('Enter = weiter', 'Enter = continue'))


def settings():
    global LANG
    _w('')
    _w(t('Einstellungen', 'Settings'), '1')
    _w(t('1) Sprache', '1) Language'), '1')
    cur = {'de': t('Deutsch', 'German'), 'en': t('Englisch', 'English')}.get(S.cfg.get('language'), t('automatisch (Systemsprache)', 'automatic (system language)'))
    _w(t('Aktuell: {0}', 'Current: {0}').format(cur))
    a = prompt(t('A = automatisch, D = Deutsch, EN = Englisch (Enter = unverändert)', 'A = automatic, D = German, EN = English (Enter = unchanged)')).strip().lower()
    changed = False
    if a in ('a', 'auto', 'd', 'de', 'e', 'en'):
        S.cfg['language'] = None if a in ('a', 'auto') else ('de' if a.startswith('d') else 'en')
        LANG = S.cfg['language'] or system_lang()
        changed = True
    _w(t('2) Logs behalten (Tage)', '2) Keep logs (days)'), '1')
    a = prompt('[{0}] {1}'.format(S.cfg.get('log_days'), t('(Enter = unverändert)', '(Enter = unchanged)'))).strip()
    if a:
        if a.isdigit() and int(a) >= 1:
            S.cfg['log_days'] = int(a)
            changed = True
        else:
            note(t('Ungültige Eingabe (ganze Zahl ab 1), nichts geändert.', 'Invalid input (whole number from 1), nothing changed.'))
    _w(t('3) Berichtsordner', '3) Report folder'), '1')
    a = prompt('[{0}] {1}'.format(S.cfg.get('report_dir') or t('Standard', 'default'), t('(- = Standard, Enter = unverändert)', '(- = default, Enter = unchanged)'))).strip()
    if a:
        S.cfg['report_dir'] = None if a == '-' else os.path.expanduser(a.strip('"\''))
        changed = True
    _w(t('4) Einmal am Tag beim Start nach einer neuen Version schauen', '4) Look for a new version once a day at start'), '1')
    a = prompt(t('Aktuell: {0}. J = ja, N = nein (Enter = unverändert)', 'Current: {0}. Y = yes, N = no (Enter = unchanged)').format(
        t('ja', 'yes') if S.cfg.get('update_check', True) else t('nein', 'no'))).strip().lower()
    if a[:1] in ('j', 'y'):
        S.cfg['update_check'] = True
        changed = True
    elif a[:1] == 'n':
        S.cfg['update_check'] = False
        S.cfg['update_available'] = None
        changed = True
    if changed:
        if save_cfg():
            ok(t('Einstellungen gespeichert.', 'Settings saved.'))
        else:
            note(t('Einstellungen konnten nicht gespeichert werden.', 'Settings could not be saved.'))
    time.sleep(1)


def menu():
    while True:
        print('\033[2J\033[H' if S.color else '', end='')
        header()
        if S.args.dry:
            note(t('Modus "Nur anzeigen": es wird nichts verändert.', 'Mode "display only": nothing is changed.'))
        _w('')
        for i, m in enumerate(MODULES, 1):
            _w('[{0:2}]{1} {2:<30} {3}'.format(i, '*' if m[3] else ' ', mname(m), mdesc(m)))
        _w('')
        _w(t('[S] Standardlauf (* markiert)   [K] Komplett (alles außer den interaktiven Modulen)   [E] Einstellungen   [H] Hilfe   [0] Beenden',
             '[S] Standard run (* marked)   [K] Complete (all except the interactive modules)   [E] Settings   [H] Help   [0] Exit'))
        _w(t('[U] Nach neuer Version von PC Maintenance suchen und aktualisieren', '[U] Look for a new version of PC Maintenance and update'))
        a = prompt(t('Auswahl (z. B. 2,9,13 oder S):', 'Choice (e.g. 2,9,13 or S):')).strip()
        if a == '0':
            return []
        if a.lower() == 'e':
            settings()
            continue
        if a.lower() in ('h', '?'):
            show_info()
            continue
        if a.lower() == 'u':
            self_update(restart=True)
            prompt(t('Enter = weiter', 'Enter = continue'))
            continue
        tokens = []
        for x in re.split(r'[,;\s]+', a):
            if x.isdigit() and 1 <= int(x) <= len(MODULES):
                tokens.append(MODULES[int(x) - 1][0])
            elif x.lower() == 's':
                tokens.append('standard')
            elif x.lower() == 'k':
                tokens.append('komplett')
            elif x:
                tokens.append(x)
        ids = resolve(tokens)
        if ids:
            return ids
        note(t('Keine gültige Auswahl.', 'No valid choice.'))
        time.sleep(2)


def run_selection(ids):
    S.results = []
    chosen = [m for m in MODULES if m[0] in ids and not (m[4] and S.args.unattended)]
    for n, m in enumerate(chosen, 1):
        step('[{0}/{1}] {2}'.format(n, len(chosen), mname(m)))
        before = S.notes
        start = time.time()
        status = 'OK'
        try:
            m[5]()
        except KeyboardInterrupt:
            raise
        except Exception as ex:   # one broken module must not stop the others
            status = 'Fehler'
            note(t('{0} fehlgeschlagen: {1}', '{0} failed: {1}').format(mname(m), ex))
        cnt = S.notes - before
        if status == 'OK' and cnt > 0:
            status = 'Hinweise'
        S.results.append({'Id': m[0], 'Modul': mname(m), 'Status': status, 'Hinweise': cnt, 'Dauer': time.strftime('%H:%M:%S', time.gmtime(time.time() - start))})
    S.hist_before, S.hist_now = None, None
    if chosen:
        old = [h for h in load_history() if h.get('Computer') == socket.gethostname()]
        S.hist_before = old[-1] if old else None
        S.hist_now = new_history_entry(','.join(m[0] for m in chosen), sum(r['Hinweise'] for r in S.results), len([r for r in S.results if r['Status'] == 'Fehler']))
        if not S.args.dry:
            save_history(S.hist_now)
            S.cfg['last_run'] = dt.datetime.now().strftime('%Y-%m-%d %H:%M')
            S.cfg['last_modules'] = ','.join(ids)
            save_cfg()


def summary():
    step(t('Zusammenfassung', 'Summary'))
    words = {'OK': 'OK', 'Hinweise': t('Hinweise', 'Notes'), 'Fehler': t('Fehler', 'Error')}
    table(S.results, [(t('Modul', 'Module'), lambda r: r['Modul']), (t('Status', 'Status'), lambda r: words[r['Status']]),
                      (t('Hinweise', 'Notes'), lambda r: r['Hinweise']), (t('Dauer', 'Duration'), lambda r: r['Dauer'])])
    if any(r['Status'] == 'Fehler' for r in S.results):
        note(t('Mindestens ein Modul ist fehlgeschlagen (Details im Protokoll).', 'At least one module failed (details in the log).'))
    show_comparison()
    if S.log_path:
        info(t('Protokoll: {0}', 'Log: {0}').format(S.log_path))
    if (S.reboot or reboot_required()) and not S.args.dry:
        note(t('Ein Neustart ist nötig, um die Änderungen abzuschließen.', 'A restart is needed to finish the changes.'))
        if ask(t('Jetzt neu starten?', 'Restart now?')):
            close_log()
            subprocess.call(['systemctl', 'reboot'])
    else:
        ok(t('Kein Neustart erforderlich.', 'No restart required.'))


# ---------------------------------------------------------------
# Timer (scheduled run) and menu shortcut
# ---------------------------------------------------------------
UNIT = 'pc-maintenance'


CRON_FILES = ('/etc/periodic/monthly/pc-maintenance', '/etc/cron.monthly/pc-maintenance')


def install_timer():
    script = os.path.abspath(__file__)
    mods = ' --modules ' + shlex.quote(','.join(S.args.modules)) if S.args.modules else ''
    if not systemd_running():   # without systemd: cron (Alpine: /etc/periodic, others: /etc/cron.monthly)
        folder = next((os.path.dirname(f) for f in CRON_FILES if os.path.isdir(os.path.dirname(f))), None)
        if not folder:
            note(t('Weder systemd noch ein cron-Monatsordner gefunden (/etc/periodic/monthly, /etc/cron.monthly).',
                   'Neither systemd nor a monthly cron folder found (/etc/periodic/monthly, /etc/cron.monthly).'))
            return 1
        path = os.path.join(folder, 'pc-maintenance')
        try:
            with open(path, 'w') as f:
                f.write('#!/bin/sh\n# PC Maintenance, unattended once a month\nPCM_USER={0} exec {1} {2} --unattended --lang {3}{4}\n'.format(
                    shlex.quote(S.user.pw_name), sys.executable, shlex.quote(script), LANG, mods))
            os.chmod(path, 0o755)
        except OSError as ex:
            note(t('Einrichtung fehlgeschlagen: {0}', 'Setup failed: {0}').format(ex))
            return 1
        ok(t('Zeitplan eingerichtet (cron): {0}. Entfernen: --remove-timer', 'Schedule set up (cron): {0}. Remove it with --remove-timer').format(path))
        info(t('Hinweis: Das Skript muss an diesem Ort bleiben ({0}).', 'Note: the script has to stay in this place ({0}).').format(script))
        return 0
    service = ('[Unit]\nDescription=PC Maintenance (unattended run)\nWants=network-online.target\nAfter=network-online.target\n\n'
               '[Service]\nType=oneshot\nEnvironment=PCM_USER={0}\nExecStart={1} {2} --unattended --lang {3}{4}\n').format(
        S.user.pw_name, sys.executable, shlex.quote(script), LANG, mods)
    timer = '[Unit]\nDescription=PC Maintenance every month\n\n[Timer]\nOnCalendar=monthly\nPersistent=true\nRandomizedDelaySec=1h\n\n[Install]\nWantedBy=timers.target\n'
    try:
        with open('/etc/systemd/system/{0}.service'.format(UNIT), 'w') as f:
            f.write(service)
        with open('/etc/systemd/system/{0}.timer'.format(UNIT), 'w') as f:
            f.write(timer)
    except OSError as ex:
        note(t('Einrichtung fehlgeschlagen: {0}', 'Setup failed: {0}').format(ex))
        return 1
    run(['systemctl', 'daemon-reload'])
    rc, o = run(['systemctl', 'enable', '--now', UNIT + '.timer'], show=True)
    if rc == 0:
        ok(t('Zeitplan eingerichtet: läuft einmal im Monat unbeaufsichtigt ({0}.timer). Entfernen: --remove-timer',
             'Schedule set up: runs unattended once a month ({0}.timer). Remove it with --remove-timer').format(UNIT))
        info(t('Hinweis: Das Skript muss an diesem Ort bleiben ({0}).', 'Note: the script has to stay in this place ({0}).').format(script))
        return 0
    note(t('systemctl meldet Code {0}.', 'systemctl reports code {0}.').format(rc))
    return 1


def remove_timer():
    for f in CRON_FILES:
        if os.path.exists(f):
            os.unlink(f)
    run(['systemctl', 'disable', '--now', UNIT + '.timer'])
    for ext in ('service', 'timer'):
        try:
            os.unlink('/etc/systemd/system/{0}.{1}'.format(UNIT, ext))
        except OSError:
            pass
    run(['systemctl', 'daemon-reload'])
    ok(t('Zeitplan entfernt.', 'Schedule removed.'))
    return 0


def install_shortcut():
    launcher = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'start-pc-maintenance.sh')
    desktop = ('[Desktop Entry]\nType=Application\nName=PC Maintenance\nComment={0}\nExec=sh {1}\nTerminal=true\nIcon=utilities-system-monitor\nCategories=System;\n').format(
        t('Wartung für Linux', 'Maintenance for Linux'), shlex.quote(launcher))
    path = os.path.join(S.home, '.local', 'share', 'applications', 'pc-maintenance.desktop')
    try:
        write_text(path, desktop)
    except OSError as ex:
        note(t('Verknüpfung nicht erstellt: {0}', 'Shortcut not created: {0}').format(ex))
        return 1
    ok(t('Eintrag "PC Maintenance" im Anwendungsmenü erstellt: {0}', 'Entry "PC Maintenance" created in the application menu: {0}').format(path))
    return 0


# ---------------------------------------------------------------
# Start
# ---------------------------------------------------------------
def open_log():
    try:
        make_dir(log_dir())
        S.log_path = os.path.join(log_dir(), 'pc-maintenance_{0}.log'.format(dt.datetime.now().strftime('%Y-%m-%d_%H-%M')))
        S.log = open(S.log_path, 'a', encoding='utf-8')
        own(S.log_path)
        S.log.write('PC Maintenance (Linux) {0} - {1}\n'.format(VERSION, ' '.join(sys.argv[1:])))
    except OSError:
        S.log, S.log_path = None, None


def close_log():
    if S.log:
        try:
            S.log.close()
        except OSError:
            pass
        S.log = None


def parse_args(argv):
    p = argparse.ArgumentParser(prog='pc_maintenance.py', description='PC Maintenance for Linux / PC Maintenance für Linux')
    p.add_argument('-m', '--modules', '--module', nargs='+', help='Modules without menu, e.g. --modules Updates,Sicherheit  (also: standard, all)')
    p.add_argument('--dry-run', '--nur-anzeigen', dest='dry', action='store_true', help='Check and report only, change nothing / nur anzeigen')
    p.add_argument('--unattended', '--unbeaufsichtigt', action='store_true', help='No questions, no restart; without --modules the standard run')
    p.add_argument('--lang', '--sprache', choices=['de', 'en'], help='Language / Sprache')
    p.add_argument('--report-dir', help='Folder for reports')
    p.add_argument('--install-timer', action='store_true', help='Run unattended once a month (systemd timer; with --modules only those)')
    p.add_argument('--remove-timer', action='store_true', help='Remove the monthly timer')
    p.add_argument('--install-shortcut', action='store_true', help='Add "PC Maintenance" to the application menu')
    p.add_argument('--list', action='store_true', help='List the modules and exit')
    p.add_argument('--self-update', '--selbst-update', action='store_true', help='Look for a new version on GitHub and install it (with --dry-run only check)')
    p.add_argument('--remote', '--fernabfrage', nargs='+', metavar='HOST', help='Read-only status of other Linux PCs over SSH, e.g. --remote user@pc2 pc3')
    p.add_argument('--status-json', action='store_true', help=argparse.SUPPRESS)
    p.add_argument('--no-sudo', action='store_true', help=argparse.SUPPRESS)
    p.add_argument('--version', action='version', version='PC Maintenance (Linux) ' + VERSION)
    return p.parse_args(argv)


def main(argv=None):
    global LANG
    argv = sys.argv[1:] if argv is None else argv
    S.args = parse_args(argv)
    S.user = find_user()
    S.home = S.user.pw_dir
    S.data = os.path.join(S.home, '.local', 'share', 'pc-maintenance')
    S.cfg = load_cfg()
    LANG = S.args.lang or S.cfg.get('language') or system_lang()
    S.color = sys.stdout.isatty() and os.environ.get('NO_COLOR') is None

    if S.args.list:
        for i, m in enumerate(MODULES, 1):
            print('{0:2}{1} {2:<14} {3:<30} {4}{5}'.format(i, '*' if m[3] else ' ', m[0], mname(m), mdesc(m), t('  (interaktiv)', '  (interactive)') if m[4] else ''))
        return 0

    if platform.system() != 'Linux':
        print(t('Dieses Programm ist für Linux. Unter Windows Start-Wartung.bat benutzen.', 'This program is for Linux. On Windows use Start-Wartung.bat.'))
        return 2
    if S.args.status_json:   # remote side of --remote: no rights, no log, only the status
        return status_json()
    if S.args.remote:        # runs as the normal user, so that ssh uses the user's keys
        return remote_query(S.args.remote)

    if os.geteuid() != 0 and not S.args.no_sudo:
        tool = which('sudo') or which('doas')
        if not tool:
            print(t('Bitte als root starten, z. B.: su -c "sh start-pc-maintenance.sh" (weder sudo noch doas gefunden).',
                    'Please start as root, e.g.: su -c "sh start-pc-maintenance.sh" (neither sudo nor doas found).'))
            return 2
        name = os.path.basename(tool)
        print(t('Administratorrechte werden angefordert ({0}) ...', 'Requesting administrator rights ({0}) ...').format(name))
        if is_steamos():
            print(t('SteamOS: sudo braucht ein Passwort für den Benutzer "{0}". Noch keins gesetzt? Im Terminal (Konsole) einmal: passwd',
                    'SteamOS: sudo needs a password for the user "{0}". None set yet? Run once in the terminal (Konsole): passwd').format(S.user.pw_name))
        extra = [] if S.args.lang else ['--lang', LANG]
        # doas does not pass on SUDO_USER, so the real user goes along as PCM_USER
        pre = [name, '--'] if name == 'sudo' else [name, 'env', 'PCM_USER=' + S.user.pw_name]
        os.execvp(tool, pre + [sys.executable, os.path.abspath(__file__)] + argv + extra)

    if getattr(S, 'cfg_broken', False):
        note(t('Einstellungsdatei unlesbar, es gelten die Standardwerte. Kopie: {0}.broken', 'Settings file unreadable, defaults apply. Copy: {0}.broken').format(cfg_path()))

    if S.args.install_timer:
        return install_timer()
    if S.args.remove_timer:
        return remove_timer()
    if S.args.install_shortcut:
        return install_shortcut()
    if S.args.self_update:
        return self_update()

    open_log()
    if not S.args.dry:
        prune_logs(quiet=True)
    try:
        if S.args.modules or S.args.unattended:
            ids = resolve(S.args.modules or ['standard'])
            _w('')
            header()
            if S.args.dry:
                note(t('Modus "Nur anzeigen": es wird nichts verändert.', 'Mode "display only": nothing is changed.'))
            run_selection(ids)
            summary()
            return 1 if any(r['Status'] == 'Fehler' for r in S.results) else 0
        if not S.cfg.get('info_shown'):
            show_info()
            S.cfg['info_shown'] = True
            save_cfg()
        check_update_quietly()
        while True:
            ids = menu()
            if not ids:
                break
            run_selection(ids)
            summary()
            prompt(t('Enter für zurück zum Menü', 'Enter to go back to the menu'))
        return 0
    except KeyboardInterrupt:
        _w('')
        note(t('Abgebrochen.', 'Cancelled.'))
        return 130
    finally:
        close_log()


if __name__ == '__main__':
    sys.exit(main())
