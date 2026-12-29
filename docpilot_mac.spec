# -*- mode: python ; coding: utf-8 -*-
"""macOS build of DocPilot. Built on GitHub by .github/workflows/build-mac.yml;
the Windows build is docpilot.spec and does not use this file.

The PW artwork and Word templates are private and are NOT in this build:
tools/package_mac.py adds them on the release machine.
"""
import os
import re
import sys

sys.path.insert(0, os.path.abspath('.'))
from backend.version import VERSION

# one list of modules for both systems: docpilot.spec's, without the Word COM ones
source = open('docpilot.spec', encoding='utf-8').read()
names = re.search(r'hiddenimports = \[(.*?)\n\]', source, re.S).group(1)
names = re.sub(r'#.*', '', names)
hiddenimports = [n for n in re.findall(r"'([^']+)'", names)
                 if n not in ('win32com', 'win32com.client', 'pythoncom', 'pywintypes')]
hiddenimports += ['backend.mac', 'backend.mac_update', 'backend.mac_selftest',
                  'backend.usage_log', 'backend.pipeline.engine']

a = Analysis(
    ['desktop_launcher.py'],
    pathex=['.'],
    datas=[('assets', 'assets'), ('frontend/dist', 'frontend/dist'),
           ('mac/docx_parts_folder.txt', 'docx/parts')],
    hiddenimports=hiddenimports,
    excludes=['matplotlib', 'numpy.testing', 'PIL.ImageQt', 'win32com', 'pythoncom', 'winreg'],
)
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name='DocPilot', console=False, upx=False)
coll = COLLECT(exe, a.binaries, a.datas, name='DocPilot', upx=False)
app = BUNDLE(
    coll,
    name='DocPilot.app',
    icon='build_mac/docpilot.icns',
    bundle_identifier='live.pw.docpilot',
    version=VERSION,
    info_plist={
        'NSAppleEventsUsageDescription':
            'DocPilot uses Microsoft Word to lay out the pages of your documents.',
        'NSHighResolutionCapable': True,
        'LSMinimumSystemVersion': '12.0',
    },
)
