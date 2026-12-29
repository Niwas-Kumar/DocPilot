import os
import threading
import time
_word_lock = threading.Lock()
WD_EXPORT_PDF = 17
WD_DO_NOT_SAVE = 0
ATTEMPTS = 3
RETRY_PAUSE = 2.0

def _kill_orphan_word():
    if os.name != 'nt':
        return
    try:
        import subprocess
        subprocess.run(['taskkill', '/F', '/IM', 'WINWORD.EXE'], capture_output=True, timeout=15, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    except Exception:
        pass

def _export_once(docx_path, pdf_path):
    from . import engine
    if engine.name() != 'com':
        engine.export(docx_path, pdf_path)
        return
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(docx_path, ReadOnly=True, AddToRecentFiles=False)
        doc.ExportAsFixedFormat(OutputFileName=pdf_path, ExportFormat=WD_EXPORT_PDF, OpenAfterExport=False, OptimizeFor=0, CreateBookmarks=0, DocStructureTags=False, BitmapMissingFonts=True)
    finally:
        try:
            if doc is not None:
                doc.Close(WD_DO_NOT_SAVE)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

def docx_to_pdf(docx_path: str, pdf_path: str) -> str:
    docx_path = os.path.abspath(docx_path)
    pdf_path = os.path.abspath(pdf_path)
    last = None
    with _word_lock:
        for attempt in range(1, ATTEMPTS + 1):
            try:
                if os.path.exists(pdf_path):
                    os.remove(pdf_path)
            except OSError:
                pass
            try:
                _export_once(docx_path, pdf_path)
                if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                    return pdf_path
                last = 'Word reported success but wrote no PDF'
            except Exception as exc:
                last = f'{type(exc).__name__}: {exc}'
            if attempt < ATTEMPTS:
                _kill_orphan_word()
                time.sleep(RETRY_PAUSE * attempt)
    raise RuntimeError(f'Word could not convert {os.path.basename(docx_path)} after {ATTEMPTS} attempts ({last}). Close any open Word windows and run the job again; if it keeps happening, send this file.')
