import csv
import getpass
import json
import os
import socket
import sys
import threading
import time
import uuid
import zipfile
from datetime import datetime
from . import mac, version
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIELDS = ('event_id', 'time', 'date', 'user', 'computer', 'version', 'category', 'category_id', 'source', 'document', 'test', 'status', 'error', 'pdfs', 'pages', 'seconds', 'build')
CSV_NAME = 'DocPilot_usage_log.csv'
PENDING_NAME = 'pending.jsonl'
SEND_EVERY = 15 * 60
BATCH = 200
_lock = threading.Lock()
_wake = threading.Event()
_thread = None

def installed():
    return bool(getattr(sys, 'frozen', False))

def log_dir():
    if os.environ.get('DOCPILOT_USAGE_DIR'):
        return os.environ['DOCPILOT_USAGE_DIR']
    if installed() and sys.platform == 'darwin':
        return os.path.join(mac.SUPPORT, 'usage')
    base = os.environ.get('LOCALAPPDATA')
    if installed() and base:
        return os.path.join(base, 'DocPilot', 'usage')
    return os.path.join(ROOT, 'work', 'usage')

def sending_enabled():
    if os.environ.get('DOCPILOT_USAGE_SEND') == '0':
        return False
    return bool(version.USAGE_LOG_URL) and (installed() or os.environ.get('DOCPILOT_USAGE_SEND') == '1')

def _windows_user():
    try:
        return os.environ.get('USERNAME') or getpass.getuser()
    except Exception:
        return ''

def _pdf_pages(path):
    try:
        import fitz
        with fitz.open(path) as doc:
            return len(doc)
    except Exception:
        return 0

def deliverables(job):
    paths = []
    for attr in ('output_path', 'companion_pdf', 'writing_pdf'):
        try:
            p = getattr(job, attr)
        except Exception:
            p = None
        if p and p not in paths and os.path.isfile(p):
            paths.append(p)
    pdfs = pages = 0
    for p in paths:
        low = p.lower()
        if low.endswith('.pdf'):
            pdfs += 1
            pages += _pdf_pages(p)
        elif low.endswith('.zip'):
            try:
                import fitz
                with zipfile.ZipFile(p) as z:
                    for name in z.namelist():
                        if name.lower().endswith('.pdf'):
                            pdfs += 1
                            try:
                                with fitz.open(stream=z.read(name), filetype='pdf') as doc:
                                    pages += len(doc)
                            except Exception:
                                pass
            except Exception:
                pass
    return (pdfs, pages)

def _test_name(job):
    d = getattr(job, 'details', None) or {}
    for key in ('code', 'test_name', 'date', 'series'):
        value = d.get(key)
        if value and isinstance(value, str):
            return value.strip()[:80]
    cover = getattr(job, 'cover', None) or {}
    return (cover.get('date') or '').strip()[:80]

def make_row(job):
    from .categories import get_category
    cat = get_category(job.category_id) or {}
    finished = job.finished or time.time()
    when = datetime.fromtimestamp(finished)
    document = job.display_name or ''
    if getattr(job, 'display_name2', None):
        document += ' + ' + job.display_name2
    if getattr(job, 'tab', None) and job.tab.get('name'):
        document += f" [{job.tab['name']}]"
    pdfs, pages = deliverables(job) if job.status == 'done' else (0, 0)
    return {'event_id': uuid.uuid4().hex, 'time': when.strftime('%Y-%m-%d %H:%M:%S'), 'date': when.strftime('%Y-%m-%d'), 'user': _windows_user(), 'computer': os.environ.get('COMPUTERNAME') or socket.gethostname(), 'version': version.VERSION, 'category': cat.get('label', job.category_id), 'category_id': job.category_id, 'source': 'Google Doc link' if job.source_kind == 'link' else 'Upload', 'document': document[:200], 'test': _test_name(job), 'status': job.status, 'error': (job.error or '')[:300], 'pdfs': pdfs, 'pages': pages, 'seconds': round(finished - (job.started or finished), 1), 'build': 'installed' if installed() else 'source'}
BACKLOG_NAME = 'csv_backlog.jsonl'

def _append(row):
    folder = log_dir()
    os.makedirs(folder, exist_ok=True)
    line = json.dumps(row, ensure_ascii=False) + '\n'
    if sending_enabled():
        with open(os.path.join(folder, PENDING_NAME), 'a', encoding='utf-8') as f:
            f.write(line)
    path = os.path.join(folder, CSV_NAME)
    backlog = os.path.join(folder, BACKLOG_NAME)
    waiting = []
    if os.path.isfile(backlog):
        with open(backlog, encoding='utf-8') as f:
            waiting = [json.loads(ln) for ln in f.read().splitlines() if ln.strip()]
    try:
        new = not os.path.isfile(path)
        with open(path, 'a', newline='', encoding='utf-8-sig' if new else 'utf-8') as f:
            w = csv.DictWriter(f, fieldnames=FIELDS)
            if new:
                w.writeheader()
            for r in waiting + [row]:
                w.writerow(r)
    except PermissionError:
        with open(backlog, 'a', encoding='utf-8') as f:
            f.write(line)
        return
    if waiting:
        os.remove(backlog)

def record(job):
    try:
        row = make_row(job)
        with _lock:
            _append(row)
        _wake.set()
        return row
    except Exception as exc:
        print(f'Usage log: skipped ({type(exc).__name__}: {exc})', flush=True)
        return None

def _post(rows):
    import requests
    body = json.dumps({'key': version.USAGE_LOG_KEY, 'rows': rows}, ensure_ascii=False)
    r = requests.post(version.USAGE_LOG_URL, data=body.encode('utf-8'), headers={'Content-Type': 'text/plain; charset=utf-8'}, timeout=30)
    r.raise_for_status()
    answer = json.loads(r.text)
    if not answer.get('ok'):
        raise RuntimeError(answer.get('error') or 'the log sheet refused the rows')

def flush():
    if not sending_enabled():
        return 0
    path = os.path.join(log_dir(), PENDING_NAME)
    sent = 0
    try:
        while True:
            with _lock:
                if not os.path.isfile(path):
                    return sent
                with open(path, encoding='utf-8') as f:
                    lines = [ln for ln in f.read().splitlines() if ln.strip()]
            rows = []
            for ln in lines[:BATCH]:
                try:
                    rows.append(json.loads(ln))
                except ValueError:
                    pass
            if rows:
                _post(rows)
            with _lock:
                with open(path, encoding='utf-8') as f:
                    now = [ln for ln in f.read().splitlines() if ln.strip()]
                rest = now[len(lines[:BATCH]):]
                if rest:
                    with open(path + '.tmp', 'w', encoding='utf-8') as f:
                        f.write('\n'.join(rest) + '\n')
                    os.replace(path + '.tmp', path)
                else:
                    os.remove(path)
            sent += len(rows)
            if not rest:
                return sent
    except Exception as exc:
        print(f'Usage log: {sent} sent, the rest wait ({type(exc).__name__}: {exc})', flush=True)
        return sent

def _loop():
    while True:
        flush()
        _wake.wait(SEND_EVERY)
        _wake.clear()
        time.sleep(2)

def start():
    global _thread
    try:
        if _thread is None and sending_enabled():
            _thread = threading.Thread(target=_loop, name='usage-log', daemon=True)
            _thread.start()
    except Exception as exc:
        print(f'Usage log sender not started ({type(exc).__name__}: {exc})', flush=True)
