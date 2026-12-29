import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid
import zipfile
from lxml import etree
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
MARK = 'dpmark'
BUSY = 600

class LayoutError(RuntimeError):
    pass

def _w(tag):
    return f'{{{W}}}{tag}'

def word_app():
    for base in ('/Applications', os.path.expanduser('~/Applications')):
        path = os.path.join(base, 'Microsoft Word.app')
        if os.path.isdir(path):
            return path
    return None

def soffice():
    from .. import mac
    for path in (os.environ.get('DOCPILOT_SOFFICE'), '/Applications/LibreOffice.app/Contents/MacOS/soffice', os.path.expanduser('~/Applications/LibreOffice.app/Contents/MacOS/soffice'), os.path.join(mac.SUPPORT, 'LibreOffice.app/Contents/MacOS/soffice')):
        if path and os.path.isfile(path):
            return path
    return None

def name():
    forced = os.environ.get('DOCPILOT_ENGINE')
    if forced:
        return forced
    if sys.platform != 'darwin':
        return 'com'
    return 'word-mac' if word_app() else 'libreoffice'

def label():
    return {'com': 'Microsoft Word', 'word-mac': 'Microsoft Word for Mac', 'libreoffice': 'LibreOffice'}.get(name(), name())
_SCRIPT = '\non run argv\n\tset inPath to item 1 of argv\n\tset outPath to item 2 of argv\n\tset pre to item 3 of argv\n\tset out to ""\n\twith timeout of 600 seconds\n\t\ttell application "Microsoft Word"\n\t\t\tset oldAlerts to display alerts\n\t\t\tset display alerts to alerts none\n\t\t\tset d to missing value\n\t\t\ttry\n\t\t\t\topen file name inPath without confirm conversions and add to recent files\n\t\t\t\tset d to active document\n\t\t\t\trepaginate d\n\t\t\t\tif pre is not "" then\n\t\t\t\t\tset out to "total" & tab & (compute statistics d statistic statistic pages) & linefeed\n\t\t\t\t\trepeat with b in (get bookmarks of d)\n\t\t\t\t\t\tset nm to name of b\n\t\t\t\t\t\tif nm starts with pre then\n\t\t\t\t\t\t\tset pg to get range information (text object of b) information type active end page number\n\t\t\t\t\t\t\tset out to out & nm & tab & pg & linefeed\n\t\t\t\t\t\tend if\n\t\t\t\t\tend repeat\n\t\t\t\tend if\n\t\t\t\tif outPath is not "" then save as d file name outPath file format format PDF without add to recent files\n\t\t\t\tclose d saving no\n\t\t\t\tset display alerts to oldAlerts\n\t\t\ton error msg number n\n\t\t\t\ttry\n\t\t\t\t\tif d is not missing value then close d saving no\n\t\t\t\tend try\n\t\t\t\tset display alerts to oldAlerts\n\t\t\t\terror msg number n\n\t\t\tend try\n\t\tend tell\n\tend timeout\n\treturn out\nend run\n'

def _word_stage():
    path = os.path.expanduser('~/Library/Group Containers/UBF8T346G9.Office/DocPilot')
    os.makedirs(path, exist_ok=True)
    return path

def _run_word(src, pdf, prefix):
    stage = tempfile.mkdtemp(prefix='job_', dir=_word_stage())
    try:
        inside = os.path.join(stage, 'in.docx')
        _rewrite(src, inside, _swap_missing_fonts)
        out = os.path.join(stage, 'out.pdf') if pdf else ''
        try:
            r = subprocess.run(['/usr/bin/osascript', '-', inside, out, prefix], input=_SCRIPT, capture_output=True, text=True, timeout=BUSY + 30)
        except subprocess.TimeoutExpired:
            raise LayoutError('Word did not answer - it may be showing a message. Open Word, close any message, and run the job again.')
        if r.returncode:
            err = (r.stderr or '').strip()
            if '-1743' in err or 'Not authori' in err:
                raise LayoutError('macOS is not letting DocPilot use Word. Open System Settings > Privacy & Security > Automation, switch on Microsoft Word under DocPilot, and run the job again.')
            raise LayoutError(f'Word for Mac: {err[-300:]}')
        if pdf:
            if not os.path.isfile(out) or not os.path.getsize(out):
                raise LayoutError('Word reported success but wrote no PDF')
            shutil.copyfile(out, pdf)
        rows = dict((ln.split('\t') for ln in r.stdout.splitlines() if '\t' in ln))
        total = int(rows.pop('total', 0))
        return ({k: int(v) for k, v in rows.items()}, total)
    finally:
        shutil.rmtree(stage, ignore_errors=True)
_FILTER = 'pdf:writer_pdf_Export:{"ExportBookmarksToPDFDestination":{"type":"boolean","value":"true"},"ExportBookmarks":{"type":"boolean","value":"false"},"ReduceImageResolution":{"type":"boolean","value":"false"},"UseLosslessCompression":{"type":"boolean","value":"false"},"Quality":{"type":"long","value":"95"}}'
_COMPLEX = (('b', 'bCs'), ('i', 'iCs'), ('sz', 'szCs'))

def _mirror_complex(root):
    for rpr in root.iter(_w('rPr')):
        if rpr.find(_w('cs')) is not None or rpr.find(_w('rtl')) is not None:
            continue
        for plain, twin in _COMPLEX:
            old, src = (rpr.find(_w(twin)), rpr.find(_w(plain)))
            if old is not None:
                rpr.remove(old)
            if src is not None:
                el = etree.Element(_w(twin), attrib=dict(src.attrib))
                src.addnext(el)
_STAND_INS = {'Nirmala UI': 'Noto Sans Devanagari', 'Mangal': 'Noto Sans Devanagari', 'Kokila': 'Noto Sans Devanagari', 'Utsaah': 'Noto Sans Devanagari', 'Cambria': 'Caladea'}

def _swap_missing_fonts(root):
    from .. import mac
    if not mac.IS_MAC:
        return
    have = mac.installed_families()
    for fonts in root.iter(_w('rFonts')):
        for attr, family in fonts.attrib.items():
            new = _STAND_INS.get(family)
            if new and family.lower() not in have:
                fonts.set(attr, new)

def _put_spacing(ppr, values):
    el = ppr.find(_w('spacing'))
    if el is None:
        before = ('pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid')
        el = etree.Element(_w('spacing'))
        ppr.insert(sum((1 for c in ppr if etree.QName(c).localname in before)), el)
    for k, v in values.items():
        el.set(k, v)

def _table_spacing(docx_path):
    with zipfile.ZipFile(docx_path) as z:
        styles = {s.get(_w('styleId')): s for s in etree.fromstring(z.read('word/styles.xml')).iter(_w('style'))}
    default = next((k for k, s in styles.items() if s.get(_w('type')) == 'paragraph' and s.get(_w('default')) in ('1', 'true')), None)

    def spacing(style_id):
        out, seen = ({}, set())
        while style_id in styles and style_id not in seen:
            seen.add(style_id)
            el = styles[style_id].find(f"{_w('pPr')}/{_w('spacing')}")
            for k, v in (el.attrib if el is not None else {}).items():
                out.setdefault(k, v)
            based = styles[style_id].find(_w('basedOn'))
            style_id = based.get(_w('val')) if based is not None else None
        return out

    def change(root):
        for tbl in list(root.iter(_w('tbl'))):
            nxt = tbl.getnext()
            if nxt is not None and nxt.tag == _w('tbl'):
                tbl.addnext(etree.fromstring(f'<w:p xmlns:w="{W}"><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>'))
            style = tbl.find(f"{_w('tblPr')}/{_w('tblStyle')}")
            wanted = spacing(style.get(_w('val'))) if style is not None else {}
            if not wanted:
                continue
            for p in tbl.iter(_w('p')):
                if next((a for a in p.iterancestors() if a.tag in (_w('tbl'), _w('txbxContent')))) is not tbl:
                    continue
                ppr = p.find(_w('pPr'))
                if ppr is None:
                    ppr = etree.Element(_w('pPr'))
                    p.insert(0, ppr)
                named = ppr.find(_w('pStyle'))
                own = spacing(named.get(_w('val')) if named is not None else default)
                el = ppr.find(_w('spacing'))
                have = dict(el.attrib) if el is not None else {}
                add = {k: v for k, v in wanted.items() if k not in have and k not in own}
                if add:
                    _put_spacing(ppr, add)
    return change

def _blank_first_footers(path):
    rel, part = ('rIdDocPilotBlank', 'footerDocPilotBlank.xml')
    r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    with zipfile.ZipFile(path) as z:
        parts = [(i, z.read(i)) for i in z.infolist()]
    data = {i.filename: d for i, d in parts}
    root = etree.fromstring(data['word/document.xml'])
    touched = has_footer = False
    for sect in root.iter(_w('sectPr')):
        kinds = {f.get(_w('type')) for f in sect.findall(_w('footerReference'))}
        if 'first' in kinds:
            break
        has_footer = has_footer or 'default' in kinds
        title = sect.find(_w('titlePg'))
        if not has_footer or title is None or title.get(_w('val')) in ('0', 'false', 'off'):
            continue
        ref = etree.Element(_w('footerReference'))
        ref.set(_w('type'), 'first')
        ref.set(f'{{{r_ns}}}id', rel)
        sect.insert(sum((1 for c in sect if c.tag in (_w('headerReference'), _w('footerReference')))), ref)
        touched = True
        break
    if not touched:
        return
    data['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    data['word/_rels/document.xml.rels'] = data['word/_rels/document.xml.rels'].replace(b'</Relationships>', f'<Relationship Id="{rel}" Type="{r_ns}/footer" Target="{part}"/></Relationships>'.encode())
    data['[Content_Types].xml'] = data['[Content_Types].xml'].replace(b'</Types>', f'<Override PartName="/word/{part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'.encode())
    data['word/' + part] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="{W}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p></w:ftr>'.encode()
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name_, d in data.items():
            z.writestr(name_, d)

def _rewrite(src, dst, *changes):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item)
            if re.fullmatch('word/(document|styles|numbering|header\\d*|footer\\d*|footnotes)\\.xml', item.filename):
                root = etree.fromstring(data)
                for change in changes:
                    change(root)
                data = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            zout.writestr(item, data)
_profile = None
_profile_lock = threading.Lock()

def _lo_profile():
    global _profile
    with _profile_lock:
        if _profile is None:
            _profile = os.path.join(tempfile.gettempdir(), f'docpilot_lo_{os.getpid()}')
        return 'file:///' + _profile.replace('\\', '/').lstrip('/')

def _run_libreoffice(src, pdf):
    exe = soffice()
    if exe is None:
        from .. import mac
        exe = mac.fetch_libreoffice()
    stage = tempfile.mkdtemp(prefix='docpilot_lo_job_')
    try:
        inside = os.path.join(stage, 'in.docx')
        _rewrite(src, inside, _mirror_complex, _swap_missing_fonts, _table_spacing(src))
        _blank_first_footers(inside)
        try:
            r = subprocess.run([exe, '-env:UserInstallation=' + _lo_profile(), '--headless', '--norestore', '--convert-to', _FILTER, '--outdir', stage, inside], capture_output=True, text=True, errors='replace', timeout=BUSY)
        except subprocess.TimeoutExpired:
            raise LayoutError('LibreOffice took too long on this file')
        out = os.path.join(stage, 'in.pdf')
        if not os.path.isfile(out) or not os.path.getsize(out):
            raise LayoutError(f'LibreOffice wrote no PDF ({(r.stderr or r.stdout).strip()[-200:]})')
        import fitz
        with fitz.open(out) as doc:
            total = len(doc)
            pages = {k: v['page'] + 1 for k, v in doc.resolve_names().items() if v.get('page', -1) >= 0}
        if pdf:
            shutil.copyfile(out, pdf)
        return (pages, total)
    finally:
        shutil.rmtree(stage, ignore_errors=True)

def _run(src, pdf=None, prefix=''):
    return _run_word(src, pdf, prefix) if name() == 'word-mac' else _run_libreoffice(src, pdf)

def export(docx_path, pdf_path):
    _run(docx_path, pdf_path)

def _body(docx_path):
    with zipfile.ZipFile(docx_path) as z:
        root = etree.fromstring(z.read('word/document.xml'))
    return (root, root.find(_w('body')))

def _write_marked(docx_path, root, out):
    with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item)
            if item.filename == 'word/document.xml':
                data = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            zout.writestr(item, data)

def _bookmark(paragraph, key, uid):
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        el = etree.SubElement(paragraph, _w(tag))
        el.set(_w('id'), str(uid))
        if tag == 'bookmarkStart':
            el.set(_w('name'), key)

def _pages_of(docx_path, root, marks, pdf_path=None):
    for n, (key, p) in enumerate(marks.items()):
        _bookmark(p, f'{MARK}{key}', 900000 + n)
    copy = os.path.join(tempfile.gettempdir(), f'docpilot_marks_{uuid.uuid4().hex}.docx')
    try:
        _write_marked(docx_path, root, copy)
        found, total = _run(copy, pdf_path, MARK)
    finally:
        try:
            os.remove(copy)
        except OSError:
            pass
    return ({k: found[f'{MARK}{k}'] for k in marks if f'{MARK}{k}' in found}, total)

def _paragraphs(body):
    out = []

    def walk(el):
        for child in el:
            if child.tag == _w('p'):
                out.append(child)
            elif child.tag == _w('tr'):
                walk(child)
                last = next((p for p in reversed(list(child.iter(_w('p')))) if not any((a.tag == _w('txbxContent') for a in p.iterancestors()))), None)
                out.append(last)
            elif child.tag in (_w('tbl'), _w('tc'), _w('sdt'), _w('sdtContent'), _w('ins'), _w('customXml'), _w('smartTag')):
                walk(child)
    walk(body)
    blocks = [c for c in body if c.tag in (_w('p'), _w('tbl'))]
    if blocks and blocks[-1].tag == _w('tbl'):
        out.append(None)
    return out

def pages_of_paragraphs(docx_path, indices, pdf_path=None):
    root, body = _body(docx_path)
    paras = _paragraphs(body)
    want = {i: paras[i] for i in indices if 0 <= i < len(paras) and paras[i] is not None}
    pages, total = _pages_of(docx_path, root, want, pdf_path)
    return (pages, total)

def locate_pages(docx_path, targets):
    n = len(_paragraphs(_body(docx_path)[1]))
    step = 40 if name() == 'word-mac' else 1
    pages, total = pages_of_paragraphs(docx_path, range(0, n, step))
    if step > 1:
        near = set()
        for t in targets:
            after = next((i for i in sorted(pages) if pages[i] >= t), n)
            near.update(range(max(0, after - step), min(n, after)))
        if near:
            pages.update(pages_of_paragraphs(docx_path, sorted(near))[0])
    return ({t: next((i for i in sorted(pages) if pages[i] >= t), n) for t in targets}, total)

def pages_of_cells(docx_path, match):
    root, body = _body(docx_path)
    marks, order = ({}, [])
    for tbl in body.iter(_w('tbl')):
        if any((a.tag in (_w('tbl'), _w('txbxContent')) for a in tbl.iterancestors())):
            continue
        for tc in tbl.iter(_w('tc')):
            if next((a for a in tc.iterancestors() if a.tag == _w('tbl'))) is not tbl:
                continue
            paras = [p for p in tc.iter(_w('p')) if not any((a.tag == _w('txbxContent') for a in p.iterancestors()))]
            text = ' '.join((''.join((t.text or '' for t in p.iter(_w('t')))) for p in paras))
            target = match(text)
            if target is not None and target not in order and paras:
                marks[len(order)] = paras[-1]
                order.append(target)
    pages, total = _pages_of(docx_path, root, marks)
    return ({order[k]: v for k, v in pages.items()}, total)

def pages_of_bookmarks(docx_path, prefix):
    root, body = _body(docx_path)
    ends = {e.get(_w('id')): e for e in body.iter(_w('bookmarkEnd'))}
    marks, names = ({}, [])
    for start in body.iter(_w('bookmarkStart')):
        key = start.get(_w('name'), '')
        if not key.startswith(prefix):
            continue
        at = ends.get(start.get(_w('id')), start)
        p = next((a for a in at.iterancestors() if a.tag == _w('p')), None)
        if p is None:
            p = next((a for a in start.iterancestors() if a.tag == _w('p')), None)
        if p is not None:
            marks[len(names)] = p
            names.append(key[len(prefix):])
    pages, _ = _pages_of(docx_path, root, marks)
    return {names[k]: v for k, v in pages.items()}
