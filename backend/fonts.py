import os
import shutil
import sys
import threading
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FONT_DIR = os.path.join(ROOT, 'assets', 'fonts')
REG_KEY = 'Software\\Microsoft\\Windows NT\\CurrentVersion\\Fonts'
BUNDLED = [('Baloo2-Regular.ttf', 'Baloo 2', 'Baloo 2 (TrueType)'), ('Baloo2-Bold.ttf', 'Baloo 2', 'Baloo 2 Bold (TrueType)'), ('RozhaOne-Regular.ttf', 'Rozha One', 'Rozha One (TrueType)'), ('Karma-Regular.ttf', 'Karma', 'Karma (TrueType)'), ('Karma-Bold.ttf', 'Karma', 'Karma Bold (TrueType)'), ('BakbakOne-Regular.ttf', 'Bakbak One', 'Bakbak One (TrueType)')]
_lock = threading.Lock()
_done = None

def installed_families():
    import re
    import winreg
    names = set()
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            key = winreg.OpenKey(root, REG_KEY)
        except OSError:
            continue
        try:
            i = 0
            while True:
                try:
                    value_name, _, _ = winreg.EnumValue(key, i)
                except OSError:
                    break
                i += 1
                label = re.sub('\\s*\\((TrueType|OpenType|VGA res)\\)\\s*$', '', value_name, flags=re.I)
                for part in label.split('&'):
                    names.add(part.strip().lower())
        finally:
            key.Close()
    return names

def _available(family, names):
    low = family.lower()
    return any((n == low or n.startswith(low + ' ') for n in names))

def _register_session(path):
    try:
        import ctypes
        from ctypes import wintypes
        ctypes.windll.gdi32.AddFontResourceW(ctypes.c_wchar_p(path))
        ctypes.windll.user32.SendMessageTimeoutW(wintypes.HWND(65535), wintypes.UINT(29), wintypes.WPARAM(0), wintypes.LPARAM(0), wintypes.UINT(2), wintypes.UINT(1000), None)
    except Exception:
        pass

def _install_one(filename, value_name, dest_dir):
    import winreg
    src = os.path.join(FONT_DIR, filename)
    dest = os.path.join(dest_dir, filename)
    if not os.path.exists(src):
        raise FileNotFoundError(src)
    os.makedirs(dest_dir, exist_ok=True)
    if not os.path.exists(dest) or os.path.getsize(dest) != os.path.getsize(src):
        try:
            shutil.copyfile(src, dest)
        except OSError:
            if not os.path.exists(dest):
                raise
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, REG_KEY) as key:
        winreg.SetValueEx(key, value_name, 0, winreg.REG_SZ, dest)
    _register_session(dest)
    return dest

def ensure_fonts(force=False):
    global _done
    with _lock:
        if _done is not None and (not force):
            return _done
        report = []
        if sys.platform == 'darwin':
            from . import mac
            _done = mac.install_fonts(BUNDLED, FONT_DIR)
            return _done
        if not sys.platform.startswith('win'):
            _done = [('(all)', 'skipped', 'not Windows')]
            return _done
        try:
            names = installed_families()
        except Exception as exc:
            names = set()
            report.append(('(registry)', 'failed', f'{type(exc).__name__}: {exc}'))
        dest_dir = os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Microsoft', 'Windows', 'Fonts')
        seen = set()
        for filename, family, value_name in BUNDLED:
            try:
                if _available(family, names):
                    if family not in seen:
                        report.append((family, 'present', 'already installed - left alone'))
                        seen.add(family)
                    continue
                dest = _install_one(filename, value_name, dest_dir)
                report.append((family, 'installed', dest))
            except Exception as exc:
                report.append((family, 'failed', f'{type(exc).__name__}: {exc}'))
        _done = report
        return report

def summary(report=None):
    report = report if report is not None else ensure_fonts()
    installed = sorted({f for f, s, _ in report if s == 'installed'})
    present = sorted({f for f, s, _ in report if s == 'present'})
    failed = sorted({f for f, s, _ in report if s == 'failed'})
    bits = []
    if installed:
        bits.append('installed ' + ', '.join(installed))
    if present:
        bits.append('already present ' + ', '.join(present))
    if failed:
        bits.append('could not install ' + ', '.join(failed))
    return 'Bundled fonts: ' + ('; '.join(bits) if bits else 'nothing to do') + '.'
if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    for row in ensure_fonts(force=True):
        print(f'  {row[0]:12} {row[1]:10} {row[2]}')
    print(summary())
