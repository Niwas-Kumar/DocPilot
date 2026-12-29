import json
import os
import re
import shutil
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from . import fonts as _fonts
from . import updater, version
from .categories import CATEGORIES, get_category
from .jobs import manager, Job, WORK
from .drive import DriveError, SignInNeeded, link_tab, list_tabs
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FRONTEND_DIST = os.path.join(ROOT, 'frontend', 'dist')
app = FastAPI(title='DocPilot', version=version.VERSION)
from .weekly_api import router as weekly_router
app.include_router(weekly_router)

@app.on_event('startup')
def _install_bundled_fonts():
    try:
        print(_fonts.summary(), flush=True)
    except Exception as exc:
        print(f'Bundled fonts: skipped ({type(exc).__name__}: {exc}).', flush=True)

@app.on_event('startup')
def _start_usage_log():
    from . import usage_log
    usage_log.start()

@app.on_event('startup')
def _clear_old_work():
    if not os.path.isdir(WORK):
        return
    for name in os.listdir(WORK):
        path = os.path.join(WORK, name)
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
        else:
            try:
                os.remove(path)
            except OSError:
                pass

@app.get('/api/categories')
def categories():
    return CATEGORIES

@app.get('/api/tabs')
def tabs(link: str):
    try:
        found = list_tabs(link)
    except SignInNeeded:
        raise HTTPException(400, "This doc is PW-only, so its tab list cannot be read. Share it as 'Anyone with the link can view', or copy the link of the one tab you want - that tab is formatted on its own.")
    except DriveError as e:
        raise HTTPException(400, str(e))
    except Exception:
        raise HTTPException(400, "Could not read the doc's tabs - check the link.")
    return {'tabs': found, 'linked': link_tab(link)}

def _save_upload(job_dir, upload, data):
    name = os.path.basename(upload.filename or 'input.docx')
    if not name.lower().endswith('.docx'):
        raise HTTPException(400, 'Only .docx files are supported (export Google Docs as .docx or paste its link)')
    os.makedirs(job_dir, exist_ok=True)
    safe = re.sub('[<>:"/\\\\|?*]', '_', name)
    path = os.path.join(job_dir, safe)
    with open(path, 'wb') as f:
        f.write(data)
    return (name, path)

@app.post('/api/jobs')
async def create_job(category_id: str=Form(...), link: str=Form(None), link2: str=Form(None), start_page: str=Form(None), end_page: str=Form(None), file: UploadFile=File(None), file2: UploadFile=File(None), cover_date: str=Form(None), cover_index: str=Form(None), cover_shorts: str=Form(None), cover_qr: str=Form(None), cover_index2: str=Form(None), ts_series: str=Form(None), ts_testname: str=Form(None), ts_testno: str=Form(None), ts_type: str=Form(None), ts_subject: str=Form(None), ts_code: str=Form(None), ts_marks: str=Form(None), ts_permark: str=Form(None), ts_time: str=Form(None), ts_year: str=Form(None), tab_id: str=Form(None), tab_name: str=Form(None), weekly_source_id: str=Form(None), weekly_sections: str=Form(None), weekly_date: str=Form(None), weekly_series: str=Form(None), weekly_code: str=Form(None), weekly_series_list: str=Form(None), weekly_questions_only: str=Form(None)):
    cat = get_category(category_id)
    if cat is None:
        raise HTTPException(400, 'Unknown category')
    if not cat['ready']:
        raise HTTPException(400, "This category's template is not configured yet. Share a sample input & output pair to enable it.")
    if cat.get('weekly'):
        from .weekly_api import cached_source, validated_selection
        from .weekly_source import read_source
        from datetime import datetime
        path, name = cached_source(weekly_source_id)
        qonly = (weekly_questions_only or '').strip().lower() in ('1', 'true', 'yes', 'on')
        ids = validated_selection(path, weekly_sections, qonly)
        source = read_source(path, answers=not qonly)
        extra = {}
        if qonly:
            extra['questions_only'] = True
        if weekly_series_list not in (None, '', '[]'):
            from .categories import WEEKLY_SERIES
            try:
                picked = json.loads(weekly_series_list)
            except ValueError:
                picked = None
            if not isinstance(picked, list) or any((p not in WEEKLY_SERIES for p in picked)) or len(set(picked)) != len(picked):
                raise HTTPException(400, 'Unknown test series. Tick the series from the list.')
            if picked:
                extra['series_list'] = [s for s in WEEKLY_SERIES if s in picked]
        if cat.get('weekly_code'):
            code = ' '.join((weekly_code or '').split())
            if not code:
                raise HTTPException(400, 'Enter the test code (for example WT ETH & CA 02).')
            if len(code) > 40:
                raise HTTPException(400, 'The test code is too long. Keep it under 40 characters.')
            job = Job(category_id, 'upload', path, name, section_ids=ids, details={'code': code, **extra})
            manager.submit(job)
            return job.to_dict()
        date = (weekly_date or source.date).strip()
        try:
            date = datetime.strptime(date.replace('/', '-').replace('.', '-'), '%d-%m-%Y').strftime('%d-%m-%Y')
        except ValueError:
            raise HTTPException(400, 'Enter a valid weekly test date as DD-MM-YYYY.')
        job = Job(category_id, 'upload', path, name, section_ids=ids, details={'date': date, 'series': (weekly_series or source.series).strip()[:160], **extra})
        manager.submit(job)
        return job.to_dict()
    if file is None and (not link):
        raise HTTPException(400, 'Provide a file upload or a Google Drive link')
    needs_two = cat.get('files', 1) == 2
    if needs_two and file2 is None and (not link2):
        slots = cat.get('slots') or ['English paper', 'Hindi paper']
        raise HTTPException(400, f'This category needs two files: the {slots[0]} and the {slots[1]}.')

    def as_page(value, label):
        if value in (None, '', 'null'):
            return None
        try:
            n = int(str(value).strip())
        except ValueError:
            raise HTTPException(400, f'{label} must be a whole number')
        if n < 1:
            raise HTTPException(400, f'{label} must be 1 or greater')
        return n
    sp = as_page(start_page, 'Start page')
    ep = as_page(end_page, 'End page')
    if cat.get('pages') == 'none':
        sp = ep = None
    if sp and ep and (ep < sp):
        raise HTTPException(400, 'End page cannot be before the start page')
    cover = None
    if cat.get('cover'):
        cover = {'date': (cover_date or '').strip(), 'index': (cover_index or '').strip(), 'shorts': (cover_shorts or '').strip(), 'qr': (cover_qr or '').strip(), 'index2': (cover_index2 or '').strip()}
    details = {}
    if cat.get('test_fields'):
        typed = {'series': ts_series, 'testname': ts_testname, 'testno': ts_testno, 'type': ts_type, 'subject': ts_subject, 'code': ts_code, 'marks': ts_marks, 'permark': ts_permark, 'time': ts_time, 'year': ts_year}
        details = {k: ' '.join((v or '').split()) for k, v in typed.items() if k in cat['test_fields'] and (v or '').strip()}
        for key, label in (('marks', 'Total marks'), ('time', 'Time')):
            if key in details:
                as_page(details[key], label)
                details[key] = str(int(details[key]))
        if 'permark' in details:
            if not re.fullmatch('\\d{1,2}(\\.\\d)?', details['permark']) or float(details['permark']) == 0:
                raise HTTPException(400, 'Marks per question must be a number like 2 or 2.5')
            details['permark'] = f"{float(details['permark']):g}"
        if 'testno' in details:
            if not re.fullmatch('\\d{1,3}', details['testno']):
                raise HTTPException(400, 'Test number must be a number like 08')
            details['testno'] = details['testno'].zfill(2)
        if 'year' in details and (not re.fullmatch('20\\d\\d', details['year'])):
            raise HTTPException(400, 'Target year must be a year like 2027')
        if details.get('type') not in (None, 'Sectional', 'Full Length'):
            raise HTTPException(400, 'Test series type must be Sectional or Full Length')
        if 'code' in details:
            details['code'] = details['code'].upper()
    if file is not None:
        job = Job(category_id, 'upload', '', '', start_page=sp, end_page=ep, cover=cover, details=details)
        job_dir = os.path.join(WORK, job.id)
        name, path = _save_upload(job_dir, file, await file.read())
        job.display_name, job.source = (name, path)
        if needs_two and file2 is not None:
            name2, path2 = _save_upload(job_dir, file2, await file2.read())
            job.display_name2, job.source2 = (name2, path2)
    else:
        tab = None
        if cat.get('tabs'):
            tid = (tab_id or '').strip() or link_tab(link)
            if tid:
                if not re.fullmatch('t\\.[0-9a-z]+', tid):
                    raise HTTPException(400, 'Unknown tab id')
                tab = {'id': tid, 'name': ' '.join((tab_name or '').split())[:80]}
        job = Job(category_id, 'link', link.strip(), f"{tab['name']}.docx" if tab and tab['name'] else 'link', start_page=sp, end_page=ep, cover=cover, details=details, tab=tab)
        if needs_two and link2:
            job.source2 = link2.strip()
            job.display_name2 = 'link'
    manager.submit(job)
    return job.to_dict()

@app.post('/api/test-details')
def preview_test_details(category_id: str=Form(...), link: str=Form(None), file: UploadFile=File(None), tab_id: str=Form(None), tab_name: str=Form(None)):
    import tempfile
    from .drive import download_docx
    from .document_details import extract_details
    cat = get_category(category_id)
    if not cat or not cat.get('ready') or (not cat.get('test_fields')):
        raise HTTPException(400, 'Choose a configured Test Series category')
    if file is None and (not link):
        raise HTTPException(400, 'Provide a document or a Drive link')
    tab = None
    if tab_id:
        if not cat.get('tabs') or not re.fullmatch('t\\.[0-9a-z]+', tab_id):
            raise HTTPException(400, 'Unknown tab id')
        tab = {'id': tab_id, 'name': ' '.join((tab_name or '').split())[:80]}
    os.makedirs(WORK, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='details_', dir=WORK) as folder:
        try:
            if file is not None:
                name, path = _save_upload(folder, file, file.file.read())
            else:
                path = download_docx(link.strip(), folder, browser=False, tab=tab)
                name = os.path.basename(path)
            return extract_details(path, cat['test_fields'], source_name=name)
        except SignInNeeded:
            raise HTTPException(400, 'This source needs your signed-in browser. Enter its details here, or leave them blank to use the document when it is processed.')
        except DriveError as exc:
            raise HTTPException(400, str(exc))
        except HTTPException:
            raise
        except Exception:
            raise HTTPException(400, 'Could not read test details from this DOCX. Enter them manually or keep the document values.')

@app.get('/api/jobs')
def list_jobs():
    return manager.list()

@app.post('/api/jobs/{job_id}/stop')
def stop_job(job_id: str):
    if not manager.stop(job_id):
        raise HTTPException(404, 'Job not found or not stoppable')
    return {'ok': True}

@app.delete('/api/jobs/{job_id}')
def remove_job(job_id: str):
    if not manager.remove(job_id):
        raise HTTPException(400, 'Job not found or still running (stop it first)')
    return {'ok': True}

@app.get('/api/jobs/{job_id}/download')
def download(job_id: str, fmt: str=''):
    job = manager.jobs.get(job_id)
    if job is None or job.status != 'done' or (not job.output_path):
        raise HTTPException(404, 'Output not available')
    path = job.output_path
    fmt = fmt.lower().lstrip('.')
    if fmt == 'check':
        path = job.format_report
        if not path:
            raise HTTPException(404, 'No weekly format report for this job')
        return FileResponse(path, media_type='application/json', filename=os.path.basename(path))
    if fmt == 'questions':
        path = job.writing_pdf
        if not path:
            raise HTTPException(404, 'No writing PDF for this job')
    elif fmt and fmt not in ('pdf', 'docx'):
        raise HTTPException(400, 'Unknown download format')
    if fmt in ('docx', 'pdf') and (not path.lower().endswith('.' + fmt)):
        path = job.companion('.' + fmt)
        if not path:
            raise HTTPException(404, f'No {fmt.upper()} file for this job')
    name = os.path.basename(path)
    media = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' if name.lower().endswith('.docx') else 'application/zip' if name.lower().endswith('.zip') else 'application/pdf'
    return FileResponse(path, media_type=media, filename=name)

@app.get('/api/update')
def update_check():
    return updater.check()

@app.get('/api/update/status')
def update_status():
    return updater.status()

@app.post('/api/update/download')
def update_download():
    try:
        updater.start_download()
    except updater.UpdateError as e:
        raise HTTPException(400, str(e))
    return updater.status()

@app.post('/api/update/install')
def update_install():
    busy = [j for j in manager.list() if j['status'] in ('queued', 'running')]
    if busy:
        raise HTTPException(409, f'{len(busy)} job(s) still running or queued - let them finish (or stop them), then install.')
    try:
        updater.install()
    except updater.UpdateError as e:
        raise HTTPException(400, str(e))
    return {'state': 'installing'}

@app.exception_handler(Exception)
async def unhandled(request, exc):
    return JSONResponse(status_code=500, content={'detail': str(exc)})

@app.middleware('http')
async def fresh_page(request, call_next):
    response = await call_next(request)
    if request.url.path in ('/', '/index.html'):
        response.headers['Cache-Control'] = 'no-cache'
    return response
if os.path.isdir(FRONTEND_DIST):
    app.mount('/', StaticFiles(directory=FRONTEND_DIST, html=True), name='static')
