import os
import shutil
import subprocess
import sys
from . import mac
LOG = os.path.expanduser('~/Library/Logs/DocPilot/update.log')
SCRIPT = '#!/bin/bash\nAPP="$1"; NEW="$2"; PID="$3"; RUNNING="$4"; OLD="$(dirname "$NEW")/previous.app"\nsay() { echo "$(date \'+%Y-%m-%d %H:%M:%S\') $*"; }\nanswers() {\n    port=$(sed -nE \'s/.*"port": *([0-9]+).*/\\1/p\' "$RUNNING" 2>/dev/null)\n    [ -n "$port" ] && /usr/bin/curl -fs --max-time 3 "http://127.0.0.1:$port/api/update/status" >/dev/null\n}\nfor i in $(seq 1 60); do kill -0 "$PID" 2>/dev/null || break; sleep 1; done\nkill -9 "$PID" 2>/dev/null\nrm -f "$RUNNING"\nrm -rf "$OLD"\nmv "$APP" "$OLD" || { say "could not move the old version"; /usr/bin/open "$APP"; exit 1; }\nif mv "$NEW" "$APP"; then\n    /usr/bin/xattr -cr "$APP" 2>/dev/null\n    /usr/bin/codesign --force --sign - "$APP" 2>&1\n    /usr/bin/open "$APP"\n    for i in $(seq 1 60); do\n        sleep 2\n        if answers; then say "updated"; rm -rf "$OLD"; exit 0; fi\n    done\n    say "the new version did not start"\n    /usr/bin/pkill -9 -f "$APP/Contents/MacOS/DocPilot"\nfi\nrm -rf "$APP"\nmv "$OLD" "$APP" && say "the previous version was put back"\n/usr/bin/open "$APP"\nexit 1\n'

def bundle():
    path = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(sys.executable))))
    return path if path.endswith('.app') else None

def install(zip_path):
    from .updater import UpdateError
    app = bundle()
    if app is None or not os.access(os.path.dirname(app), os.W_OK) or (not os.access(app, os.W_OK)):
        raise UpdateError(f'DocPilot cannot replace itself here. Open the downloaded installer instead: {zip_path}')
    stage = os.path.join(os.path.dirname(zip_path), 'stage')
    shutil.rmtree(stage, ignore_errors=True)
    r = subprocess.run(['/usr/bin/ditto', '-x', '-k', zip_path, stage], capture_output=True, text=True)
    new = os.path.join(stage, 'Install DocPilot.app', 'Contents', 'Resources', 'DocPilot.app')
    if r.returncode or not os.access(os.path.join(new, 'Contents', 'MacOS', 'DocPilot'), os.X_OK):
        raise UpdateError('The downloaded update is damaged - try again.')
    script = os.path.join(stage, 'swap.sh')
    with open(script, 'w', encoding='utf-8', newline='\n') as fh:
        fh.write(SCRIPT)
    os.makedirs(os.path.dirname(LOG), exist_ok=True)
    with open(LOG, 'ab') as log:
        subprocess.Popen(['/bin/bash', script, app, new, str(os.getpid()), os.path.join(mac.SUPPORT, 'running.json')], stdin=subprocess.DEVNULL, stdout=log, stderr=log, close_fds=True, start_new_session=True)
