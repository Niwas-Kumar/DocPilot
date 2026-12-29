import glob
import hashlib
import os
import shutil
import subprocess
import sys
import threading
IS_MAC = sys.platform == 'darwin'
SUPPORT = os.path.expanduser('~/Library/Application Support/DocPilot')
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIBREOFFICE_VERSION = '26.8.4'
LIBREOFFICE_URL = 'https://download.documentfoundation.org/libreoffice/stable/{v}/mac/{arch}/LibreOffice_{v}_MacOS_{file_arch}.dmg'

def work_root(root):
    if IS_MAC and getattr(sys, 'frozen', False):
        return os.path.join(SUPPORT, 'work')
    return os.path.join(root, 'work')
_MAC_FONTS = {'times.ttf': (('times.ttf', 'Times New Roman.ttf'), None), 'timesbd.ttf': (('timesbd.ttf', 'Times New Roman Bold.ttf'), None), 'timesi.ttf': (('timesi.ttf', 'Times New Roman Italic.ttf'), None), 'timesbi.ttf': (('timesbi.ttf', 'Times New Roman Bold Italic.ttf'), None), 'arialbd.ttf': (('arialbd.ttf', 'Arial Bold.ttf'), None), 'arialnb.ttf': (('ARIALNB.TTF', 'Arial Narrow Bold.ttf'), None), 'cambriab.ttf': (('cambriab.ttf', 'Cambria Bold.ttf'), 'Caladea-Bold.ttf'), 'segoeuib.ttf': (('segoeuib.ttf', 'Segoe UI Bold.ttf'), 'Selawik-Bold.ttf'), 'nirmala.ttc': (('Nirmala.ttc',), None), 'nirmala.ttf': (('Nirmala.ttf', 'NirmalaUI.ttf'), 'NotoSansDevanagari-Regular.ttf'), 'nirmalab.ttf': (('NirmalaB.ttf', 'NirmalaUI-Bold.ttf'), 'NotoSansDevanagari-Bold.ttf')}
MAC_FONT_DIR = os.path.join(ROOT, 'assets', 'fonts_mac')

def _word_font_dirs():
    dirs = [os.path.expanduser('~/Library/Group Containers/UBF8T346G9.Office/FontCache/4/CloudFonts')]
    for app in ('Word', 'Excel', 'PowerPoint'):
        dirs.append(f'/Applications/Microsoft {app}.app/Contents/Resources/DFonts')
    return dirs

def font_dirs():
    return [os.path.expanduser('~/Library/Fonts'), '/Library/Fonts'] + _word_font_dirs() + ['/System/Library/Fonts/Supplemental', '/System/Library/Fonts']
_index = None

def _font_index():
    global _index
    if _index is None:
        found = {}
        for d in font_dirs():
            for path in glob.glob(os.path.join(d, '**', '*.[tToO][tT][fFcC]'), recursive=True):
                found.setdefault(os.path.basename(path).lower(), path)
        _index = found
    return _index

def font_file(name):
    if not IS_MAC:
        return os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Fonts', name)
    names, stand_in = _MAC_FONTS.get(name.lower(), ((name,), None))
    for n in names:
        path = _font_index().get(n.lower())
        if path:
            return path
    return os.path.join(MAC_FONT_DIR, stand_in or name)

def font_folder(names):
    if not IS_MAC:
        return os.path.join(os.environ.get('WINDIR', 'C:/Windows'), 'Fonts')
    folder = os.path.join(SUPPORT, 'fonts')
    os.makedirs(folder, exist_ok=True)
    for n in names:
        src, dst = (font_file(n), os.path.join(folder, n))
        if os.path.isfile(src) and (not (os.path.isfile(dst) and os.path.getsize(dst) == os.path.getsize(src))):
            shutil.copyfile(src, dst + '.tmp')
            os.replace(dst + '.tmp', dst)
    return folder
_families = None

def installed_families():
    global _families
    if _families is None:
        from fontTools.ttLib import TTCollection, TTFont
        out = set()
        paths = []
        for d in font_dirs():
            paths += glob.glob(os.path.join(d, '**', '*.[tToO][tT][fFcC]'), recursive=True)
        for path in paths:
            try:
                fonts = TTCollection(path, lazy=True).fonts if path.lower().endswith('c') else [TTFont(path, lazy=True)]
                for f in fonts:
                    for i in (1, 4, 16):
                        value = f['name'].getDebugName(i)
                        if value and (not value.startswith('.')):
                            out.add(value.strip().lower())
            except Exception:
                pass
        _families = out
    return _families

def install_fonts(bundled, source):
    global _families, _index
    dest = os.path.expanduser('~/Library/Fonts')
    os.makedirs(dest, exist_ok=True)
    names, report = (installed_families(), [])
    extra = [(f, None) for f in ('Caladea-Regular.ttf', 'Caladea-Bold.ttf', 'Caladea-Italic.ttf', 'Caladea-BoldItalic.ttf', 'NotoSansDevanagari-Regular.ttf', 'NotoSansDevanagari-Bold.ttf')]
    for filename, family in [(f, fam) for f, fam, _ in bundled] + extra:
        src = os.path.join(source if family else MAC_FONT_DIR, filename)
        try:
            if family and family.lower() in names and (not os.path.exists(os.path.join(dest, filename))):
                report.append((family, 'present', 'already installed - left alone'))
                continue
            if not os.path.exists(os.path.join(dest, filename)):
                shutil.copyfile(src, os.path.join(dest, filename))
                report.append((family or filename, 'installed', dest))
            else:
                report.append((family or filename, 'present', 'already installed'))
        except OSError as exc:
            report.append((family or filename, 'failed', f'{type(exc).__name__}: {exc}'))
    _families = _index = None
    return report
_lo_lock = threading.Lock()

def fetch_libreoffice(progress=lambda pct: None):
    import platform
    import requests
    from .pipeline.engine import soffice
    if not IS_MAC:
        raise RuntimeError('LibreOffice was not found (set DOCPILOT_SOFFICE).')
    with _lo_lock:
        if soffice():
            return soffice()
        arm = platform.machine() == 'arm64'
        url = LIBREOFFICE_URL.format(v=LIBREOFFICE_VERSION, arch='aarch64' if arm else 'x86_64', file_arch='aarch64' if arm else 'x86-64')
        os.makedirs(SUPPORT, exist_ok=True)
        dmg = os.path.join(SUPPORT, 'libreoffice.dmg')
        mount = os.path.join(SUPPORT, 'libreoffice_mount')
        app = os.path.join(SUPPORT, 'LibreOffice.app')
        try:
            want = requests.get(url + '.sha256', timeout=30)
            want.raise_for_status()
            sha, got = (hashlib.sha256(), 0)
            with requests.get(url, stream=True, timeout=60) as r, open(dmg, 'wb') as fh:
                r.raise_for_status()
                total = int(r.headers.get('Content-Length') or 0)
                for chunk in r.iter_content(1 << 20):
                    fh.write(chunk)
                    sha.update(chunk)
                    got += len(chunk)
                    if total:
                        progress(int(got * 100 / total))
            if sha.hexdigest() != want.text.split()[0].lower():
                raise RuntimeError('the download is damaged')
            os.makedirs(mount, exist_ok=True)
            subprocess.run(['/usr/bin/hdiutil', 'attach', dmg, '-nobrowse', '-readonly', '-mountpoint', mount], check=True, capture_output=True, timeout=180)
            try:
                shutil.rmtree(app + '.new', ignore_errors=True)
                subprocess.run(['/usr/bin/ditto', os.path.join(mount, 'LibreOffice.app'), app + '.new'], check=True, capture_output=True, timeout=600)
            finally:
                subprocess.run(['/usr/bin/hdiutil', 'detach', mount, '-force'], capture_output=True)
            shutil.rmtree(app, ignore_errors=True)
            os.replace(app + '.new', app)
        except Exception as exc:
            raise RuntimeError(f'This Mac has no Microsoft Word, and LibreOffice (the free stand-in) could not be downloaded ({type(exc).__name__}: {exc}). Check the internet and run the job again, or install Microsoft Word.') from exc
        finally:
            if os.path.exists(dmg):
                os.remove(dmg)
        return soffice()
