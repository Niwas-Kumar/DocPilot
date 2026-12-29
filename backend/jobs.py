import os
import shutil
import threading
import time
import traceback
import uuid
from queue import Queue, Empty
from . import mac, usage_log
from .categories import get_category
from .drive import download_docx, DriveError
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORK = os.path.join(mac.work_root(ROOT), 'jobs')
WEEKLY_CATEGORIES = ('weekly_mains_english', 'weekly_mains_offline', 'weekly_mains_hindi', 'weekly_mains_offline_hindi')

def _pipeline(name):
    from .pipeline import daily_ca
    if name == 'daily_ca':
        return daily_ca
    if name == 'daily_ca_hindi':
        from .pipeline import daily_ca_hindi
        return daily_ca_hindi
    if name == 'daily_ca_xylem':
        from .pipeline import daily_ca_xylem
        return daily_ca_xylem
    if name == 'prelims_ab':
        from .pipeline import prelims_ab
        return prelims_ab
    if name == 'prelims_qb':
        from .pipeline import prelims_qb
        return prelims_qb
    if name == 'mains_ab':
        from .pipeline import mains_ab
        return mains_ab
    if name == 'mains_ab_english':
        from .pipeline import mains_ab_english
        return mains_ab_english
    if name == 'mains_qb':
        from .pipeline import mains_qb
        return mains_qb
    if name == 'weekly_mains':
        from .pipeline import weekly_mains
        return weekly_mains
    if name == 'dea_english':
        from .pipeline import dea_english
        return dea_english
    if name == 'dea_hindi':
        from .pipeline import dea_hindi
        return dea_hindi
    if name == 'combo_english':
        from .pipeline import combo_english
        return combo_english
    if name == 'combo_hindi':
        from .pipeline import combo_hindi
        return combo_hindi
    raise ValueError(f'Unknown pipeline: {name}')

def engine_used(pipeline):
    from .pipeline import engine
    return None if pipeline == 'weekly_mains' else engine.name()

class Job:

    def __init__(self, category_id, source_kind, source, display_name, start_page=None, end_page=None, source2=None, display_name2=None, cover=None, details=None, tab=None, section_ids=None):
        self.id = uuid.uuid4().hex[:12]
        self.tab = tab
        self.section_ids = section_ids
        self.category_id = category_id
        self.source_kind = source_kind
        self.source = source
        self.source2 = source2
        self.display_name = display_name
        self.display_name2 = display_name2
        self.start_page = start_page
        self.end_page = end_page
        self.cover = cover or {}
        self.details = details or {}
        self.status = 'queued'
        self.stage = 'Waiting in queue'
        self.progress = 0
        self.error = None
        self.notes = []
        self.output_path = None
        self.created = time.time()
        self.started = None
        self.finished = None
        self._cancel = threading.Event()

    def cancel(self):
        self._cancel.set()

    @property
    def cancelled(self):
        return self._cancel.is_set()

    def companion(self, ext):
        if not self.output_path:
            return None
        ext = ext if ext.startswith('.') else '.' + ext
        if self.output_path.lower().endswith(ext):
            return None
        candidate = os.path.splitext(self.output_path)[0] + ext
        return candidate if os.path.exists(candidate) else None

    @property
    def companion_docx(self):
        return self.companion('.docx')

    @property
    def companion_pdf(self):
        return self.companion('.pdf')

    def _weekly_stem(self):
        if self.category_id not in WEEKLY_CATEGORIES or not self.output_path:
            return None
        for suffix in ('_Answers.pdf', '_Questions.pdf', '_Series.zip'):
            if self.output_path.endswith(suffix):
                return self.output_path.removesuffix(suffix)
        return self.output_path

    @property
    def writing_pdf(self):
        stem = self._weekly_stem()
        if stem is None:
            return None
        path = stem + '_Questions.pdf'
        return path if path != self.output_path and os.path.isfile(path) else None

    @property
    def format_report(self):
        stem = self._weekly_stem()
        if stem is None:
            return None
        path = stem + '_FormatCheck.json'
        return path if os.path.isfile(path) else None

    def to_dict(self):
        return {'id': self.id, 'category_id': self.category_id, 'source_kind': self.source_kind, 'display_name': self.display_name, 'status': self.status, 'stage': self.stage, 'progress': self.progress, 'error': self.error, 'notes': self.notes, 'output_name': os.path.basename(self.output_path) if self.output_path else None, 'docx_name': os.path.basename(self.companion_docx) if self.companion_docx else None, 'pdf_name': os.path.basename(self.companion_pdf) if self.companion_pdf else None, 'writing_pdf_name': os.path.basename(self.writing_pdf) if self.writing_pdf else None, 'format_report_name': os.path.basename(self.format_report) if self.format_report else None, 'display_name2': self.display_name2, 'tab': self.tab['name'] if self.tab else None, 'start_page': self.start_page, 'end_page': self.end_page, 'created': self.created, 'started': self.started, 'finished': self.finished}

class JobManager:

    def __init__(self):
        self.jobs: dict[str, Job] = {}
        self.order: list[str] = []
        self.queue: Queue[str] = Queue()
        self.lock = threading.Lock()
        self.worker = threading.Thread(target=self._run, daemon=True)
        self.worker.start()

    def submit(self, job: Job):
        with self.lock:
            self.jobs[job.id] = job
            self.order.append(job.id)
        self.queue.put(job.id)
        return job

    def stop(self, job_id):
        job = self.jobs.get(job_id)
        if job and job.status in ('queued', 'running'):
            job.cancel()
            if job.status == 'queued':
                job.status = 'stopped'
                job.stage = 'Stopped before start'
            return True
        return False

    def remove(self, job_id):
        job = self.jobs.get(job_id)
        if not job:
            return False
        if job.status == 'running':
            return False
        with self.lock:
            self.jobs.pop(job_id, None)
            if job_id in self.order:
                self.order.remove(job_id)
        shutil.rmtree(os.path.join(WORK, job_id), ignore_errors=True)
        return True

    def list(self):
        with self.lock:
            return [self.jobs[i].to_dict() for i in self.order if i in self.jobs]

    def _run(self):
        while True:
            try:
                jid = self.queue.get(timeout=1)
            except Empty:
                continue
            job = self.jobs.get(jid)
            if job is None or job.status != 'queued':
                continue
            if job.cancelled:
                job.status = 'stopped'
                continue
            self._process(job)

    def _process(self, job: Job):
        job.status = 'running'
        job.started = time.time()
        workdir = os.path.join(WORK, job.id)
        os.makedirs(workdir, exist_ok=True)

        def progress(stage, pct):
            job.stage = stage
            job.progress = pct
            if stage.startswith(('Cover page added', 'No cover page', 'Cover added to the PDF only')):
                if stage not in job.notes:
                    job.notes.append(stage)
        try:
            cat = get_category(job.category_id)
            if cat is None:
                raise ValueError('Unknown category')
            if not cat['ready']:
                raise ValueError("This category's template is not configured yet - share a sample input & output pair to enable it.")
            if job.source_kind == 'link':
                progress('Downloading from Google Drive', 8)
                input_path = download_docx(job.source, workdir, cancelled=lambda: job.cancelled, progress=progress, tab=job.tab)
                if job.display_name in (None, '', 'link'):
                    job.display_name = os.path.basename(input_path)
            else:
                input_path = job.source
            second_path = None
            if cat.get('files', 1) == 2:
                if not job.source2:
                    slots = cat.get('slots') or ['English paper', 'Hindi paper']
                    raise ValueError(f'This category needs two files ({slots[0]} and {slots[1]}).')
                if job.source_kind == 'link':
                    progress('Downloading second file', 12)
                    second_path = download_docx(job.source2, workdir, cancelled=lambda: job.cancelled, progress=progress)
                else:
                    second_path = job.source2
            if job.cancelled:
                raise InterruptedError('stopped')
            mod = _pipeline(cat['pipeline'])
            if mac.IS_MAC and engine_used(cat['pipeline']) == 'libreoffice':
                mac.fetch_libreoffice(lambda pct: progress(f'Downloading LibreOffice, once only ({pct}%)', 14))
            kwargs = {'variant': cat['variant'], 'progress': progress, 'cancelled': lambda: job.cancelled}
            extras = {'start_page': job.start_page, 'end_page': job.end_page, 'second_path': second_path, 'cover_date': job.cover.get('date'), 'cover_index': job.cover.get('index'), 'cover_shorts': job.cover.get('shorts'), 'cover_qr': job.cover.get('qr'), 'cover_index2': job.cover.get('index2'), 'details': job.details, 'section_ids': job.section_ids}
            import inspect
            sig = inspect.signature(mod.process)
            takes_kwargs = any((p.kind is inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()))
            for key, value in extras.items():
                if takes_kwargs or key in sig.parameters:
                    kwargs[key] = value
            result = mod.process(input_path, workdir, **kwargs)
            if isinstance(result, tuple):
                out, notes = result
                job.notes = list(notes or [])
            else:
                out = result
            if mac.IS_MAC and engine_used(cat['pipeline']) == 'libreoffice':
                job.notes.append('Laid out with LibreOffice because Microsoft Word is not on this Mac: page breaks, and start / end page numbers you typed, can be off by a page. Install Word for the same result as on Windows.')
            job.output_path = out
            job.status = 'done'
            job.stage = 'Completed'
            job.progress = 100
        except InterruptedError:
            job.status = 'stopped'
            job.stage = 'Stopped'
        except DriveError as e:
            job.status = 'error'
            job.error = str(e)
            job.stage = 'Failed'
        except Exception as e:
            traceback.print_exc()
            job.status = 'error'
            job.error = f'{type(e).__name__}: {e}'
            job.stage = 'Failed'
        finally:
            job.finished = time.time()
            usage_log.record(job)
manager = JobManager()
