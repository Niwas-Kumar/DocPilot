import hashlib
import html
import json
import os
import platform
import re
import subprocess
import sys
import tempfile
import threading
import requests
from . import version
from .drive import UA, parse_drive_link, DriveError
KEYS = ('version', 'installer', 'sha256', 'notes', 'mac_version', 'mac_installer', 'mac_sha256', 'mac_intel_installer', 'mac_intel_sha256')
DOWNLOAD_DIR = os.path.join(tempfile.gettempdir(), 'DocPilot-update')

class UpdateError(Exception):
    pass

def _manifest_url(link):
    try:
        kind, fid = parse_drive_link(link)
    except DriveError:
        return link
    if kind == 'gdoc':
        return f'https://docs.google.com/document/d/{fid}/export?format=txt'
    return f'https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t'

def parse_manifest(text):
    text = text.lstrip('\ufeff').strip()
    try:
        data = json.loads(text)
        if isinstance(data, dict):
            return {k: str(data.get(k, '')).strip() for k in KEYS}
    except ValueError:
        pass
    out = {k: '' for k in KEYS}
    notes = []
    for line in text.splitlines():
        m = re.match('^\\s*([A-Za-z0-9_]+)\\s*[:=]\\s*(.*)$', line)
        key = m.group(1).lower() if m else None
        if key in KEYS and key != 'notes':
            out[key] = m.group(2).strip()
        elif key == 'notes':
            notes.append(m.group(2).strip())
        elif line.strip():
            notes.append(line.strip())
    out['notes'] = '\n'.join((n for n in notes if n))
    return out

def check():
    info = {'current': version.LABEL, 'configured': bool(version.UPDATE_MANIFEST), 'frozen': bool(getattr(sys, 'frozen', False)), 'available': False, 'latest': None, 'notes': '', 'error': None}
    if not version.UPDATE_MANIFEST:
        return info
    try:
        r = requests.get(_manifest_url(version.UPDATE_MANIFEST), headers=UA, timeout=20)
        r.raise_for_status()
        if 'text/html' in r.headers.get('Content-Type', ''):
            raise UpdateError("the update notice is not shared as 'Anyone with the link can view'")
        m = parse_manifest(r.content.decode('utf-8', 'replace'))
    except (requests.RequestException, UpdateError) as e:
        info['error'] = f'Could not check for updates: {e}'
        return info
    if sys.platform == 'darwin':
        kind = 'mac_' if platform.machine() == 'arm64' else 'mac_intel_'
        m.update(version=m['mac_version'], installer=m[kind + 'installer'], sha256=m[kind + 'sha256'])
        if not m['version'] or not m['installer']:
            return info
    if not m['version'] or not m['installer']:
        info['error'] = 'The update notice has no version or installer link.'
        return info
    info.update(latest=m['version'], notes=m['notes'], available=version.parse(m['version']) > version.parse(version.VERSION))
    with _lock:
        _state['manifest'] = m
    return info
_lock = threading.Lock()
_state = {'state': 'idle', 'progress': 0, 'error': None, 'path': None, 'manifest': None}

def status():
    with _lock:
        return {k: _state[k] for k in ('state', 'progress', 'error')}

def _set(**kw):
    with _lock:
        _state.update(kw)

def _open_drive_file(link, sess):
    try:
        kind, fid = parse_drive_link(link)
    except DriveError as e:
        raise UpdateError(str(e))
    if kind != 'file':
        raise UpdateError('The installer link must point to the uploaded .exe file, not to a Google Doc.')
    r = sess.get('https://drive.usercontent.google.com/download', params={'id': fid, 'export': 'download', 'confirm': 't'}, headers=UA, stream=True, timeout=60)
    not_shared = UpdateError("The installer on Drive is not shared as 'Anyone with the link can view' - Drive asked for a sign-in instead of handing it over.")
    if 'accounts.google.com' in r.url or '/signin' in r.url:
        raise not_shared
    if 'text/html' in r.headers.get('Content-Type', ''):
        page = r.text
        form = re.search('<form[^>]+action="([^"]+)"', page)
        fields = dict(re.findall('<input[^>]+name="([^"]+)"[^>]+value="([^"]*)"', page))
        if form and (not html.unescape(form.group(1)).startswith('https://')):
            raise not_shared
        if not form or not fields:
            raise UpdateError("Drive did not hand over the installer - share it as 'Anyone with the link can view'.")
        r = sess.get(html.unescape(form.group(1)), params=fields, headers=UA, stream=True, timeout=60)
    if r.status_code != 200 or 'text/html' in r.headers.get('Content-Type', ''):
        raise UpdateError(f"Drive refused the installer download (HTTP {r.status_code}). Share it as 'Anyone with the link can view'.")
    return r

def _download(m):
    try:
        os.makedirs(DOWNLOAD_DIR, exist_ok=True)
        on_mac = sys.platform == 'darwin'
        path = os.path.join(DOWNLOAD_DIR, f"DocPilot-Mac-{m['version']}.zip" if on_mac else f"DocPilot-Setup-{m['version']}.exe")
        part = path + '.part'
        r = _open_drive_file(m['installer'], requests.Session())
        total = int(r.headers.get('Content-Length') or 0)
        got = 0
        sha = hashlib.sha256()
        with open(part, 'wb') as fh:
            for chunk in r.iter_content(1024 * 512):
                fh.write(chunk)
                sha.update(chunk)
                got += len(chunk)
                if total:
                    _set(progress=min(99, int(got * 100 / total)))
        with open(part, 'rb') as fh:
            if fh.read(2) != (b'PK' if on_mac else b'MZ'):
                raise UpdateError('The downloaded installer is not a ' + ('Mac ZIP' if on_mac else 'Windows program') + ' - check the installer link.')
        want = m.get('sha256', '').lower()
        if want and sha.hexdigest() != want:
            raise UpdateError("The downloaded installer does not match the update notice's sha256 - download damaged, or the notice points to the wrong file.")
        os.replace(part, path)
        _set(state='ready', progress=100, path=path)
    except Exception as e:
        _set(state='error', error=str(e) or type(e).__name__)

def start_download():
    with _lock:
        if _state['state'] in ('downloading', 'installing'):
            return
        m = _state['manifest']
    if m is None:
        info = check()
        if info['error']:
            raise UpdateError(info['error'])
        with _lock:
            m = _state['manifest']
    if version.parse(m['version']) <= version.parse(version.VERSION):
        raise UpdateError('DocPilot is already up to date.')
    _set(state='downloading', progress=0, error=None, path=None)
    threading.Thread(target=_download, args=(m,), daemon=True).start()

def install():
    if not getattr(sys, 'frozen', False):
        raise UpdateError('This copy runs from source code - updates install only into the installed DocPilot app.')
    with _lock:
        path = _state['path']
        if _state['state'] != 'ready' or not path or (not os.path.isfile(path)):
            raise UpdateError('The update has not been downloaded yet.')
        _state['state'] = 'installing'
    if sys.platform == 'darwin':
        from . import mac_update
        try:
            mac_update.install(path)
        except Exception:
            _set(state='ready')
            raise
        threading.Timer(1.5, os._exit, args=(0,)).start()
        return

    def ps_quote(s):
        return "'" + s.replace("'", "''") + "'"
    log_arg = ps_quote('/LOG="%s"' % os.path.join(DOWNLOAD_DIR, 'setup.log'))
    script = f"Wait-Process -Id {os.getpid()} -ErrorAction SilentlyContinue; $p = Start-Process -FilePath {ps_quote(path)} -PassThru -ArgumentList '/SILENT','/SUPPRESSMSGBOXES','/NORESTART','/RELAUNCH=1',{log_arg}; $p.WaitForExit(); if ($p.ExitCode -ne 0) {{ Start-Process -FilePath {ps_quote(sys.executable)} }}"
    flags = 512 | 134217728
    subprocess.Popen(['powershell', '-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', script], creationflags=flags, close_fds=True)
    threading.Timer(1.5, os._exit, args=(0,)).start()
