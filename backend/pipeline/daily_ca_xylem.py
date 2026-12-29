import copy
import os
import re
import shutil
from docx import Document
from docx.oxml import parse_xml
from lxml import etree
from docx.oxml.ns import qn
from .convert import docx_to_pdf
from .fitter import fit_document, _EnglishSpec, _positioned_tables, _unfloat_box, _norm_text, _para_text
from .styler import restyle_docx
from . import cover as _en
from . import cover_xylem
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
TEMPLATE = cover_xylem.TEMPLATE
FIRST_PAGE_NUMBER = 2
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HF_TAGS = (qn('w:headerReference'), qn('w:footerReference'))
SECT_ORDER = ['w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange']

class _XylemSpec(_EnglishSpec):
    name = 'xylem'
    content_top = 42.5
    content_bottom = 710.5
XYLEM_SPEC = _XylemSpec()

def output_name(input_stem: str) -> str:
    return f'{input_stem}_CA Analysis_Xylem_UPSC_English.pdf'
BLUE_RGB = (0.0, 0.439, 0.753)
BOX_LEFT_MIN, BOX_LEFT_MAX = (250.0, 400.0)

def _side_boxes(page):
    boxes = []
    for dr in page.get_drawings():
        r = dr['rect']
        f = dr.get('fill')
        if not f or abs(f[0] - BLUE_RGB[0]) > 0.03 or abs(f[2] - BLUE_RGB[2]) > 0.03:
            continue
        if r.width <= 2.5 and r.height >= 15 and (BOX_LEFT_MIN < r.x0 < BOX_LEFT_MAX):
            boxes.append([r.x0, r.y0, 560.0, r.y1])
    boxes.sort(key=lambda b: (round(b[0]), b[1]))
    merged = []
    for b in boxes:
        if merged and abs(merged[-1][0] - b[0]) < 1.5 and (merged[-1][3] - 3.0 <= b[1] <= merged[-1][3] + 3.0):
            merged[-1][3] = max(merged[-1][3], b[3])
        else:
            merged.append(b)
    for b in merged:
        b[1] -= 7.0
    merged.sort(key=lambda b: b[1])
    return merged

def box_collisions(pdf_path):
    import fitz
    found = []
    d = fitz.open(pdf_path)
    for pi, page in enumerate(d):
        boxes = _side_boxes(page)
        if not boxes:
            continue
        lines = []
        for b in page.get_text('dict')['blocks']:
            if b.get('type') != 0:
                continue
            for ln in b['lines']:
                t = ''.join((sp['text'] for sp in ln['spans'])).strip()
                if t:
                    lines.append((ln['bbox'], t))
        stacked = [any((o is not b and o[1] < b[1] < o[3] - 3.0 for o in boxes)) for b in boxes]
        for bi, (bx0, by0, bx1, by1) in enumerate(boxes):
            inside = sorted(((bb[1], t) for bb, t in lines if bx0 - 2 <= bb[0] <= bx0 + 20 and by0 - 2 <= bb[1] <= by0 + 24))
            header = _norm_text(inside[0][1]) if inside else ''
            crossed = any((bb[0] < bx0 - 3 and bb[2] > bx0 + 3 and (by0 < (bb[1] + bb[3]) / 2 < by1) for bb, _ in lines))
            victim = any((stacked[j] and boxes[j][1] > by0 for j in range(len(boxes)) if j != bi))
            if stacked[bi]:
                found.append((pi, header, 'it overprints the box above'))
            elif crossed and (not victim):
                found.append((pi, header, 'body text runs through it'))
    d.close()
    return found

def unfloat_colliding(styled_path, collisions, notes):
    if not collisions:
        return 0
    doc = Document(styled_path)
    body = doc.element.body
    blocks = [e for e in body if e.tag in (qn('w:p'), qn('w:tbl'))]
    wanted = {h: reason for _, h, reason in collisions if h}
    changed = 0
    for i in _positioned_tables(blocks):
        bar = next((p for p in blocks[i].iter(qn('w:p')) if _para_text(p)), None)
        if bar is None:
            continue
        key = _norm_text(_para_text(bar))
        if key in wanted and _unfloat_box(blocks[i]):
            changed += 1
            notes.append(f"Side box '{_para_text(bar)[:60]}' shown full width: {wanted[key]} when docked right (two side boxes too close).")
    if changed:
        doc.save(styled_path)
    return changed

def _reorder_sect(sect):
    rank = {qn(t): i for i, t in enumerate(SECT_ORDER)}
    kids = sorted(list(sect), key=lambda c: rank.get(c.tag, len(SECT_ORDER)))
    for c in kids:
        sect.remove(c)
    for c in kids:
        sect.append(c)
NS_A_URI = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'

def _a(tag):
    return f'{{{NS_A_URI}}}{tag}'

def _template_line_widths():
    import zipfile
    try:
        with zipfile.ZipFile(TEMPLATE) as z:
            theme = z.read('word/theme/theme1.xml').decode('utf-8')
    except Exception:
        return {}
    lst = re.search('<a:lnStyleLst>(.*?)</a:lnStyleLst>', theme, re.S)
    if not lst:
        return {}
    return {i: int(w) for i, w in enumerate(re.findall('<a:ln w="(\\d+)"', lst.group(1)), 1)}

def _pin_line_widths(root, widths):
    if not widths:
        return 0
    pinned = 0
    for sp in root.iter(f'{{{NS_WPS}}}wsp'):
        ln = next((e for e in sp.iter(_a('ln')) if e.getparent().tag.endswith('}spPr')), None)
        if ln is None or ln.get('w'):
            continue
        ref = next((e for e in sp.iter(_a('lnRef'))), None)
        try:
            idx = int(ref.get('idx')) if ref is not None else 0
        except (TypeError, ValueError):
            idx = 0
        w = widths.get(idx)
        if w:
            ln.set('w', str(w))
            pinned += 1
    return pinned

def _pin_formatting(root, header):
    for p in root.iter(qn('w:p')):
        ppr = p.find(qn('w:pPr'))
        if ppr is None:
            ppr = parse_xml(f'<w:pPr {W_NS}/>')
            p.insert(0, ppr)
        for old in ppr.findall(qn('w:spacing')):
            ppr.remove(old)
        spacing = parse_xml(f'<w:spacing {W_NS} w:before="0" w:after="0" ' + ('w:line="20" w:lineRule="exact"/>' if header else 'w:line="240" w:lineRule="auto"/>'))
        anchor = ppr.find(qn('w:rPr'))
        if anchor is not None:
            anchor.addprevious(spacing)
        else:
            ppr.append(spacing)
        targets = [ppr.find(qn('w:rPr'))] + [r.find(qn('w:rPr')) for r in p.findall(qn('w:r'))]
        holders = [ppr] + list(p.findall(qn('w:r')))
        for holder, rpr in zip(holders, targets):
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {W_NS}/>')
                holder.insert(0, rpr) if holder is not ppr else holder.append(rpr)
            if rpr.find(qn('w:rFonts')) is None:
                rpr.insert(0, parse_xml(f'<w:rFonts {W_NS} w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'))
            for tag in ('w:sz', 'w:szCs'):
                if rpr.find(qn(tag)) is None:
                    el = parse_xml(f'<{tag} {W_NS} w:val="{(2 if header else 22)}"/>')
                    rpr.append(el)

def furnish(styled_path):
    doc = Document(styled_path)
    tpl = Document(TEMPLATE)
    line_widths = _template_line_widths()
    src = tpl.element.body.find(qn('w:sectPr'))
    if src is None or src.find(qn('w:pgBorders')) is None:
        raise RuntimeError('Xylem template has no body-furniture section')
    for sect in list(doc.element.body.iter(qn('w:sectPr'))):
        for ref in [c for c in sect if c.tag in HF_TAGS]:
            rid = ref.get(qn('r:id'))
            sect.remove(ref)
            try:
                doc.part.drop_rel(rid)
            except Exception:
                pass
        refs = [copy.deepcopy(c) for c in src if c.tag in HF_TAGS and c.get(qn('w:type')) == 'default']
        for i, r in enumerate(refs):
            sect.insert(i, r)
        _en._carry_hf_parts(doc, tpl, sect)
        carried = [c for c in sect if c.tag in HF_TAGS]
        if len(carried) != len(refs):
            raise RuntimeError('Xylem header/footer parts could not be carried')
        for ref in carried:
            part = doc.part.related_parts[ref.get(qn('r:id'))]
            root = etree.fromstring(part.blob)
            _pin_formatting(root, header=ref.tag == qn('w:headerReference'))
            _pin_line_widths(root, line_widths)
            part._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        old = sect.find(qn('w:pgBorders'))
        if old is not None:
            sect.remove(old)
        sect.append(copy.deepcopy(src.find(qn('w:pgBorders'))))
        pg_src = src.find(qn('w:pgMar'))
        pg = sect.find(qn('w:pgMar'))
        if pg is None:
            pg = parse_xml(f'<w:pgMar {W_NS}/>')
            sect.append(pg)
        for k in ('w:top', 'w:right', 'w:bottom', 'w:left', 'w:header', 'w:footer', 'w:gutter'):
            v = pg_src.get(qn(k))
            if v is not None:
                pg.set(qn(k), v)
        for t in sect.findall(qn('w:titlePg')):
            sect.remove(t)
        num = sect.find(qn('w:pgNumType'))
        if num is None:
            num = parse_xml(f'<w:pgNumType {W_NS}/>')
            sect.append(num)
        num.set(qn('w:start'), str(FIRST_PAGE_NUMBER))
        _reorder_sect(sect)
    doc.save(styled_path)
    return styled_path

def process(input_docx: str, workdir: str, variant: str='English', progress=lambda stage, pct: None, cancelled=lambda: False, cover_date=None, cover_index=None, cover_shorts=None, **kw):
    os.makedirs(workdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(input_docx))[0]
    notes = []
    progress('Styling document', 20)
    styled = os.path.join(workdir, f'{stem}_styled_xylem.docx')
    restyle_docx(input_docx, styled, banner_text='Topics')
    if cancelled():
        raise InterruptedError('stopped')
    progress('Applying Xylem page furniture', 30)
    furnish(styled)
    notes.append('Xylem furniture applied: green page border, footer strip with OnlyIAS / Xylem IAS logos and ringed page numbers, no watermark, no promo page.')
    if cancelled():
        raise InterruptedError('stopped')
    progress('Checking side boxes', 34)
    probe = os.path.join(workdir, f'{stem}_xylem_probe.pdf')
    docx_to_pdf(styled, probe)
    unfloat_colliding(styled, box_collisions(probe), notes)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Fitting pages', 40)
    raw_pdf = fit_document(styled, workdir, spec=XYLEM_SPEC, progress=progress, notes=notes)
    if cancelled():
        raise InterruptedError('stopped')
    if os.path.exists(raw_pdf) and unfloat_colliding(styled, box_collisions(raw_pdf), notes):
        progress('Fitting pages (after side-box fix)', 60)
        raw_pdf = fit_document(styled, workdir, spec=XYLEM_SPEC, progress=progress, notes=notes)
        if cancelled():
            raise InterruptedError('stopped')
    if not os.path.exists(raw_pdf):
        progress('Converting to PDF (Word)', 70)
        raw_pdf = os.path.join(workdir, f'{stem}_raw_xylem.pdf')
        docx_to_pdf(styled, raw_pdf)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Finalizing', 85)
    final_pdf = os.path.join(workdir, output_name(stem))
    shutil.copy2(raw_pdf, final_pdf)
    companion = os.path.splitext(final_pdf)[0] + '.docx'
    try:
        shutil.copy2(styled, companion)
    except OSError:
        pass
    progress('Building cover page', 90)
    cover_xylem.attach_cover(input_docx, final_pdf, companion, workdir, final_pdf, companion, date_in=cover_date, index_in=cover_index, shorts_in=cover_shorts, progress=progress, notes=notes)
    progress('Done', 100)
    return (final_pdf, notes)
