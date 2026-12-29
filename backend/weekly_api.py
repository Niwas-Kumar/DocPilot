import json
import os
import re
import shutil
import time
import uuid
from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from .drive import DriveError, download_docx, parse_drive_link
from .jobs import WORK, manager
from .weekly_source import doc_parts, read_source, select_sections, write_part
router = APIRouter()
CACHE = os.path.join(WORK, 'weekly_sources')
KEEP_SECONDS = 2 * 3600

def prune_cache():
    if not os.path.isdir(CACHE):
        return
    busy = {os.path.normcase(os.path.dirname(os.path.abspath(j.source))) for j in list(manager.jobs.values()) if j.status in ('queued', 'running') and isinstance(j.source, str)}
    for name in os.listdir(CACHE):
        folder = os.path.join(CACHE, name)
        try:
            old = time.time() - os.path.getmtime(folder) > KEEP_SECONDS
        except OSError:
            continue
        if old and os.path.normcase(os.path.abspath(folder)) not in busy:
            shutil.rmtree(folder, ignore_errors=True)

def cached_source(source_id):
    if not re.fullmatch('[a-f0-9]{32}', source_id or ''):
        raise HTTPException(400, 'Read the weekly source first.')
    folder = os.path.join(CACHE, source_id)
    path = os.path.join(folder, 'source.docx')
    if not os.path.isfile(path):
        raise HTTPException(400, 'The weekly source is no longer available. Read it again.')
    with open(os.path.join(folder, 'identity.json'), encoding='utf-8') as f:
        identity = json.load(f)
    return (path, identity['name'])

def validated_selection(path, raw, questions_only=False):
    try:
        ids = json.loads(raw or '[]')
        select_sections(read_source(path, answers=not questions_only), ids)
        return ids
    except (ValueError, TypeError) as exc:
        raise HTTPException(400, str(exc))

def _snapshot(path, name, questions_only=False):
    source_id = uuid.uuid4().hex
    folder = os.path.join(CACHE, source_id)
    os.makedirs(folder, exist_ok=True)
    try:
        target = os.path.join(folder, 'source.docx')
        path(target) if callable(path) else shutil.copyfile(path, target)
        source = read_source(target, answers=not questions_only)
        with open(os.path.join(folder, 'identity.json'), 'w', encoding='utf-8') as f:
            json.dump({'name': name}, f)
        from .pipeline import docx_tools as dt
        from .weekly_source import _title_of
        from docx import Document
        _, title = _title_of(dt.block_elements(Document(target)))
        return {'source_id': source_id, 'name': name, 'test_title': title, **source.preview()}
    except Exception:
        shutil.rmtree(folder, ignore_errors=True)
        raise

def _http(exc):
    if isinstance(exc, HTTPException):
        return exc
    if isinstance(exc, (DriveError, ValueError)):
        return HTTPException(400, str(exc))
    return HTTPException(400, 'Could not read the weekly source. Check the DOCX or signed-in Chrome account.')

@router.post('/api/weekly-source')
def preview(link: str=Form(None), file: UploadFile=File(None), doc_id: str=Form(None), part: int=Form(None), questions_only: str=Form(None)):
    prune_cache()
    qonly = (questions_only or '').strip().lower() in ('1', 'true', 'yes', 'on')
    try:
        if doc_id is not None:
            if not re.fullmatch('[a-f0-9]{32}', doc_id) or part is None:
                raise HTTPException(400, 'Read the Google Doc again.')
            full = os.path.join(CACHE, doc_id, 'full.docx')
            if not os.path.isfile(full):
                raise HTTPException(400, 'The downloaded Google Doc is no longer available. Read it again.')
            parts = doc_parts(full)
            if not 0 <= part < len(parts):
                raise HTTPException(400, 'Unknown tab. Read the Google Doc again.')
            os.utime(os.path.join(CACHE, doc_id))
            return _snapshot(lambda dest: write_part(full, parts[part], dest), f"{parts[part]['label'].split(': ', 1)[-1]}.docx", qonly)
        if file is not None:
            name = os.path.basename(file.filename or 'source.docx')
            if not name.lower().endswith('.docx'):
                raise ValueError('Only DOCX is supported.')

            def save(dest):
                with open(dest, 'wb') as out:
                    shutil.copyfileobj(file.file, out)
            return _snapshot(save, name, qonly)
        if not link:
            raise HTTPException(400, 'Provide a DOCX or a Google Docs link.')
        kind, _ = parse_drive_link(link.strip())
        doc_id = uuid.uuid4().hex
        folder = os.path.join(CACHE, doc_id)
        os.makedirs(folder, exist_ok=True)
        keep = False
        try:
            downloaded = download_docx(link.strip(), folder, browser=True)
            name = os.path.basename(downloaded)
            full = os.path.join(folder, 'full.docx')
            os.replace(downloaded, full)
            parts = doc_parts(full) if kind == 'gdoc' else []
            if len(parts) > 1:
                keep = True
                return {'doc_id': doc_id, 'name': name, 'tests': [{k: p[k] for k in ('part', 'label', 'subjects')} for p in parts]}
            return _snapshot(full, name, qonly)
        finally:
            if not keep:
                shutil.rmtree(folder, ignore_errors=True)
    except Exception as exc:
        raise _http(exc)
