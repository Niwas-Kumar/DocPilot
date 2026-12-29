import os
import re
import shutil
import sys
import threading
import time
import requests
UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) DocPilot/1.0'}

class DriveError(Exception):
    pass

def parse_drive_link(url: str):
    url = url.strip()
    m = re.search('docs\\.google\\.com/document/d/([\\w-]{10,})', url)
    if m:
        return ('gdoc', m.group(1))
    m = re.search('drive\\.google\\.com/file/d/([\\w-]{10,})', url)
    if m:
        return ('file', m.group(1))
    m = re.search('[?&]id=([\\w-]{10,})', url)
    if m:
        return ('file', m.group(1))
    raise DriveError('Not a recognizable Google Drive / Docs link')

class SignInNeeded(DriveError):
    pass
TAB_ENTRY_RE = re.compile('\\{"ty":"ac","d":\\["(t\\.[0-9a-z]+)",\\[1,"((?:[^"\\\\]|\\\\.)*)"\\],\\[\\d+\\]\\]\\}')
FIRST_TAB_RE = re.compile('\\{"ty":"mkch","d":\\[\\[1,"((?:[^"\\\\]|\\\\.)*)"\\]\\]\\}')
LINK_TAB_RE = re.compile('[?&#]tab=(t\\.[0-9a-z]+)')

def link_tab(url: str):
    m = LINK_TAB_RE.search(url or '')
    return m.group(1) if m else None

def list_tabs(url: str):
    import json
    kind, fid = parse_drive_link(url)
    if kind != 'gdoc':
        return []
    r = requests.get(f'https://docs.google.com/document/d/{fid}/edit', headers=UA, timeout=60)
    if r.status_code in (401, 403) or 'accounts.google.com' in r.url:
        raise SignInNeeded('The doc is PW-only - its tab list cannot be read without the login')
    if r.status_code != 200:
        raise DriveError(f'Could not open the doc (HTTP {r.status_code}). Check the link.')
    tabs, seen = ([], set())
    entries = TAB_ENTRY_RE.findall(r.text)
    first = FIRST_TAB_RE.search(r.text)
    if first and 't.0' not in {tid for tid, _ in entries}:
        entries.insert(0, ('t.0', first.group(1)))
    for tid, raw in entries:
        if tid in seen:
            continue
        seen.add(tid)
        try:
            name = json.loads(f'"{raw}"').strip()
        except ValueError:
            name = raw.strip()
        tabs.append({'id': tid, 'name': name or tid})
    return tabs if len(tabs) > 1 else []

def download_docx(url: str, dest_dir: str, cancelled=lambda: False, progress=None, browser=True, tab=None) -> str:
    try:
        return _download_direct(url, dest_dir, cancelled, tab=tab)
    except SignInNeeded:
        if not browser:
            raise
        if progress:
            progress('Link is PW-only - downloading it through Chrome (your PW login)', 9)
        return download_via_browser(url, dest_dir, cancelled=cancelled, tab=tab)

def _tab_query(kind, tab):
    return f"&tab={tab['id']}" if kind == 'gdoc' and tab and tab.get('id') else ''

def _download_direct(url, dest_dir, cancelled, tab=None):
    kind, fid = parse_drive_link(url)
    os.makedirs(dest_dir, exist_ok=True)
    if kind == 'gdoc':
        dl = f'https://docs.google.com/document/d/{fid}/export?format=docx' + _tab_query(kind, tab)
    else:
        dl = f'https://drive.google.com/uc?export=download&id={fid}'
    sess = requests.Session()
    r = sess.get(dl, headers=UA, stream=True, timeout=60)
    if 'text/html' in r.headers.get('Content-Type', '') and kind == 'file':
        m = re.search('confirm=([\\w-]+)', r.text)
        token = m.group(1) if m else 't'
        r = sess.get(f'https://drive.google.com/uc?export=download&id={fid}&confirm={token}', headers=UA, stream=True, timeout=60)
    if r.status_code in (401, 403):
        raise SignInNeeded(f'HTTP {r.status_code}: the link needs a sign-in')
    if r.status_code != 200:
        raise DriveError(f'Download failed (HTTP {r.status_code}). Check the link, or download the file and use Local Upload instead.')
    ctype = r.headers.get('Content-Type', '')
    if 'text/html' in ctype:
        raise SignInNeeded('Drive returned a sign-in page instead of the file')
    name = None
    cd = r.headers.get('Content-Disposition', '')
    m = re.search("filename\\*=UTF-8''([^;]+)", cd) or re.search('filename="([^"]+)"', cd)
    if m:
        from urllib.parse import unquote
        name = os.path.basename(unquote(m.group(1)))
    if kind == 'gdoc' and tab and tab.get('name'):
        name = tab['name'] + '.docx'
    elif not name:
        name = fid + '.docx'
    elif not name.lower().endswith('.docx'):
        name += '.docx'
    path = _fit_name(dest_dir, name)
    with open(path, 'wb') as f:
        for chunk in r.iter_content(1024 * 256):
            if cancelled():
                f.close()
                os.remove(path)
                raise InterruptedError('stopped')
            f.write(chunk)
    if os.path.getsize(path) < 2000:
        raise DriveError('Downloaded file is suspiciously small - check link permissions.')
    return path

def _fit_name(dest_dir: str, name: str) -> str:
    name = _sanitize(name)
    stem, ext = os.path.splitext(name)
    room = 240 - len(os.path.abspath(dest_dir)) - 1 - len(ext)
    if len(stem) > room:
        stem = stem[:max(30, room)].rstrip(' .-_,')
    return os.path.join(dest_dir, stem + ext)

def _sanitize(name: str) -> str:
    name = re.sub('[\\x00-\\x1f\\x7f]+', ' ', name)
    name = re.sub(' {2,}', ' ', name)
    return re.sub('[<>:"/\\\\|?*]', '_', name).strip() or 'input.docx'
BROWSER_WAIT = 180
_browser_lock = threading.Lock()

def _known_downloads():
    try:
        import ctypes
        from ctypes import wintypes
        import uuid

        class GUID(ctypes.Structure):
            _fields_ = [('Data1', wintypes.DWORD), ('Data2', wintypes.WORD), ('Data3', wintypes.WORD), ('Data4', ctypes.c_ubyte * 8)]
        u = uuid.UUID('{374DE290-123F-4565-9164-39C4925E467B}')
        g = GUID(u.fields[0], u.fields[1], u.fields[2], (ctypes.c_ubyte * 8).from_buffer_copy(u.bytes[8:]))
        p = ctypes.c_wchar_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(g), 0, None, ctypes.byref(p)) == 0:
            path = p.value
            ctypes.windll.ole32.CoTaskMemFree(p)
            return path
    except Exception:
        pass
    return os.path.join(os.path.expanduser('~'), 'Downloads')

def _chrome_download_dirs():
    import json
    out = []
    root = os.path.expanduser('~/Library/Application Support/Google/Chrome') if sys.platform == 'darwin' else os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Google', 'Chrome', 'User Data')
    if os.path.isdir(root):
        for prof in os.listdir(root):
            pref = os.path.join(root, prof, 'Preferences')
            if not os.path.isfile(pref):
                continue
            try:
                with open(pref, encoding='utf-8') as fh:
                    d = json.load(fh).get('download', {}).get('default_directory')
                if d and os.path.isdir(d):
                    out.append(d)
            except Exception:
                pass
    return out

def download_dirs():
    dirs = [_known_downloads()] + _chrome_download_dirs()
    seen, out = (set(), [])
    for d in dirs:
        k = os.path.normcase(os.path.abspath(d))
        if k not in seen and os.path.isdir(d):
            seen.add(k)
            out.append(d)
    return out

def _chrome_exe():
    for base in (os.environ.get('PROGRAMFILES', ''), os.environ.get('PROGRAMFILES(X86)', ''), os.environ.get('LOCALAPPDATA', '')):
        exe = os.path.join(base, 'Google', 'Chrome', 'Application', 'chrome.exe')
        if base and os.path.isfile(exe):
            return exe
    return None

def _open_in_browser(url):
    import subprocess
    import webbrowser
    if sys.platform == 'darwin':
        if subprocess.run(['/usr/bin/open', '-a', 'Google Chrome', url], capture_output=True).returncode:
            webbrowser.open(url)
        return
    exe = _chrome_exe()
    if exe:
        subprocess.Popen([exe, url], close_fds=True)
    else:
        webbrowser.open(url)

def _snapshot(dirs):
    snap = {}
    for d in dirs:
        try:
            for n in os.listdir(d):
                p = os.path.join(d, n)
                snap[p] = os.path.getmtime(p)
        except OSError:
            pass
    return snap

def download_via_browser(url, dest_dir, cancelled=lambda: False, wait=BROWSER_WAIT, tab=None):
    kind, fid = parse_drive_link(url)
    dl = f'https://docs.google.com/document/d/{fid}/export?format=docx' + _tab_query(kind, tab) if kind == 'gdoc' else f'https://drive.google.com/uc?export=download&id={fid}'
    os.makedirs(dest_dir, exist_ok=True)
    with _browser_lock:
        dirs = download_dirs()
        before = _snapshot(dirs)
        start = time.time()
        _open_in_browser(dl)
        sizes = {}
        while time.time() - start < wait:
            if cancelled():
                raise InterruptedError('stopped')
            time.sleep(1)
            for p, mtime in _snapshot(dirs).items():
                if not p.lower().endswith('.docx') or os.path.basename(p).startswith('~$'):
                    continue
                if p in before and before[p] >= mtime:
                    continue
                if mtime < start - 2:
                    continue
                try:
                    size = os.path.getsize(p)
                except OSError:
                    continue
                if size > 2000 and sizes.get(p) == size:
                    name = re.sub('\\s\\(\\d+\\)(?=\\.docx$)', '', os.path.basename(p), flags=re.I)
                    if kind == 'gdoc' and tab and tab.get('name'):
                        name = tab['name'] + '.docx'
                    target = _fit_name(dest_dir, name)
                    shutil.copyfile(p, target)
                    try:
                        os.remove(p)
                    except OSError:
                        pass
                    return target
                sizes[p] = size
    raise DriveError(f'The link is PW-only and the browser did not download it within {wait // 60} min. Make sure Chrome is signed in with your PW account (open the link once to check you can see it), allow the download, or download the .docx and use Local Upload.')
