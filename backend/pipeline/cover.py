import copy
import os
import re
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from .convert import docx_to_pdf
from ..mac import font_file
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
TEMPLATE = os.path.join(ROOT, 'assets', 'cover', 'daily_ca_english_cover.docx')
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
INDEX_BOX_TOP_PT = 360.0
INDEX_BOX_H_PT = 303.6
INDEX_BOX_INSET_PT = 3.6
INDEX_BOX_BOTTOM_PT = INDEX_BOX_TOP_PT + INDEX_BOX_H_PT - INDEX_BOX_INSET_PT
BULLET_GLYPHS = '✓✔▪■•▫'
WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
VML_NS = 'urn:schemas-microsoft-com:vml'
INDEX_SIZE_STEPS = [(32, 30), (30, 28), (28, 26), (26, 24), (24, 22), (22, 20)]
SHORTS_HEADING = 'News in Shorts'
ORDINAL_RE = re.compile('^(\\d{1,2})(st|nd|rd|th)?\\b(.*)$', re.I)
DATE_IN_TITLE_RE = re.compile('(\\d{1,2})(?:st|nd|rd|th)?\\s+([A-Za-z]+)\\s+(\\d{4})')

def _style_name(doc, p_el):
    ppr = p_el.find(qn('w:pPr'))
    ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
    if ps is None:
        return ''
    sid = ps.get(qn('w:val'))
    try:
        return (doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]/w:name')[0].get(qn('w:val')) or sid).strip().lower()
    except Exception:
        return (sid or '').strip().lower()

def _text(el):
    return ' '.join(''.join((t.text or '' for t in el.iter(qn('w:t')))).split())

def extract_from_raw(raw_docx):
    doc = Document(raw_docx)
    body = doc.element.body
    date, index, shorts = ('', [], [])
    for el in body.iter(qn('w:p')):
        style = _style_name(doc, el)
        text = _text(el)
        if not text:
            continue
        in_table = any((anc.tag == qn('w:tc') for anc in el.iterancestors()))
        if style == 'heading 1' and (not in_table):
            index.append(text)
        elif style == 'title' and (not date):
            m = DATE_IN_TITLE_RE.search(text)
            if m:
                date = f'{int(m.group(1))} {m.group(2)} {m.group(3)}'
    for tbl in body.iter(qn('w:tbl')):
        rows = tbl.findall(qn('w:tr'))
        if len(rows) < 2:
            continue
        if any((len(r.findall(qn('w:tc'))) != 2 for r in rows)):
            continue
        for r in rows:
            left = _text(r.findall(qn('w:tc'))[0])
            if left:
                shorts.append(left)
        break
    return (date, index, shorts)

def _lines(value):
    if not value:
        return []
    return [ln.strip() for ln in str(value).splitlines() if ln.strip()]

def resolve(raw_docx, date_in=None, index_in=None, shorts_in=None):
    ex_date, ex_index, ex_shorts = extract_from_raw(raw_docx)
    date = (date_in or '').strip() or ex_date
    index = _lines(index_in) or ex_index
    shorts = _lines(shorts_in) or ex_shorts
    source = {'date': 'typed' if (date_in or '').strip() else 'extracted', 'index': 'typed' if _lines(index_in) else 'extracted', 'shorts': 'typed' if _lines(shorts_in) else 'extracted'}
    return (date, index, shorts, source)

def date_runs(date):
    m = ORDINAL_RE.match(date.strip())
    if not m:
        return [(date.strip(), False)]
    day, suffix, rest = (m.group(1), m.group(2), m.group(3))
    if not suffix:
        n = int(day)
        suffix = 'th' if 11 <= n % 100 <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
    return [(day, False), (suffix.lower(), True), (rest, False)]
DATE_SIZE = 32.0
SUPERSCRIPT = 0.65
ARIAL_BOLD = font_file('arialbd.ttf')
DATE_TEXT_W = 299.15 - 2 * 7.2 - 4.0

def fit_date_size(parts, width, base=DATE_SIZE):
    import fitz
    try:
        font = fitz.Font(fontfile=ARIAL_BOLD)
    except Exception:
        font = fitz.Font('hebo')
    full = sum((font.text_length(t, fontsize=base * (SUPERSCRIPT if sup else 1.0)) for t, sup in parts))
    if full <= width:
        return base
    return max(20.0, int(base * width / full * 2) / 2)

def _textboxes(body):
    return list(body.iter(qn('w:txbxContent')))

def _classify(tb):
    paras = [p for p in tb.findall(qn('w:p')) if _text(p)]
    if not paras:
        return None
    if len(paras) == 1 and DATE_IN_TITLE_RE.search(_text(paras[0])):
        return 'date'
    if len(paras) > 1:
        return 'index'
    return None

def _clone_run(proto_run, text):
    r = copy.deepcopy(proto_run)
    for t in r.findall(qn('w:t')):
        r.remove(t)
    for br in r.findall(qn('w:br')):
        r.remove(br)
    node = r.makeelement(qn('w:t'), {})
    node.set(qn('xml:space'), 'preserve')
    node.text = text
    r.append(node)
    return r

def _force_size(container, half_pts):
    for tag in ('w:sz', 'w:szCs'):
        el = container.find(qn(tag))
        if el is None:
            el = container.makeelement(qn(tag), {})
            container.append(el)
        el.set(qn('w:val'), str(half_pts))

def _fill_date(tb, date):
    paras = [p for p in tb.findall(qn('w:p')) if _text(p)]
    p = paras[0]
    proto = next((r for r in p.findall(qn('w:r')) if r.findall(qn('w:t'))), None)
    if proto is None:
        return
    for r in list(p.findall(qn('w:r'))):
        p.remove(r)
    parts = date_runs(date)
    size = fit_date_size(parts, DATE_TEXT_W)
    for text, sup in parts:
        r = _clone_run(proto, text)
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            rpr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rpr)
        if size < DATE_SIZE:
            for tag in ('w:sz', 'w:szCs'):
                el = rpr.find(qn(tag))
                if el is None:
                    el = rpr.makeelement(qn(tag), {})
                    rpr.append(el)
                el.set(qn('w:val'), str(int(size * 2)))
        va = rpr.find(qn('w:vertAlign'))
        if sup:
            if va is None:
                va = rpr.makeelement(qn('w:vertAlign'), {})
                rpr.append(va)
            va.set(qn('w:val'), 'superscript')
        elif va is not None:
            rpr.remove(va)
        p.append(r)

def _fill_index(tb, index, shorts, sizes):
    paras = tb.findall(qn('w:p'))
    tick_proto = square_proto = None
    for p in paras:
        style = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        sid = style.get(qn('w:val')) if style is not None else ''
        if sid == 'ListParagraph' and tick_proto is None and _text(p):
            tick_proto = p
        elif sid == 'ListParagraph2' and square_proto is None and _text(p):
            square_proto = p
    if tick_proto is None:
        return False
    if square_proto is None:
        square_proto = tick_proto

    def make(proto, text, half_pts):
        p = copy.deepcopy(proto)
        runs = [r for r in p.findall(qn('w:r'))]
        proto_run = next((r for r in runs if r.findall(qn('w:t'))), runs[0] if runs else None)
        for r in runs:
            p.remove(r)
        if proto_run is not None:
            p.append(_clone_run(proto_run, text))
        for r in p.findall(qn('w:r')):
            rpr = r.find(qn('w:rPr'))
            if rpr is None:
                rpr = r.makeelement(qn('w:rPr'), {})
                r.insert(0, rpr)
            _force_size(rpr, half_pts)
        ppr = p.find(qn('w:pPr'))
        if ppr is not None:
            mrpr = ppr.find(qn('w:rPr'))
            if mrpr is None:
                mrpr = ppr.makeelement(qn('w:rPr'), {})
                ppr.append(mrpr)
            _force_size(mrpr, half_pts)
        return p
    tick_sz, square_sz = sizes
    for p in paras:
        tb.remove(p)
    for line in index:
        tb.append(make(tick_proto, line, tick_sz))
    if shorts:
        tb.append(make(tick_proto, SHORTS_HEADING, tick_sz))
        for line in shorts:
            tb.append(make(square_proto, line, square_sz))
    return True

def _size_index_box(tb, height_pt):
    emu = str(int(round(height_pt * 12700)))
    for anc in tb.iterancestors():
        if anc.tag == f'{{{WPS_NS}}}wsp':
            for ext in anc.iter(qn('a:ext')):
                if ext.get('cy') is not None:
                    ext.set('cy', emu)
        elif anc.tag in (qn('wp:anchor'), qn('wp:inline')):
            ext = anc.find(qn('wp:extent'))
            if ext is not None:
                ext.set('cy', emu)
        elif anc.tag == f'{{{VML_NS}}}shape':
            style = anc.get('style') or ''
            anc.set('style', re.sub('height:[\\d.]+pt', f'height:{height_pt}pt', style))

def _strip_page_fields(doc):
    for section in doc.sections:
        for part in (section.footer, section.first_page_footer, section.header, section.first_page_header):
            try:
                root = part._element
            except Exception:
                continue
            for p in root.iter(qn('w:p')):
                runs = list(p.findall(qn('w:r')))
                inside, drop = (False, [])
                for r in runs:
                    fc = r.find(qn('w:fldChar'))
                    kind = fc.get(qn('w:fldCharType')) if fc is not None else None
                    if kind == 'begin':
                        inside = True
                    if inside:
                        drop.append(r)
                    if kind == 'end':
                        inside = False
                for r in drop:
                    p.remove(r)
                for fs in list(p.findall(qn('w:fldSimple'))):
                    p.remove(fs)

def build_cover_docx(out_path, date, index, shorts, sizes):
    doc = Document(TEMPLATE)
    _strip_page_fields(doc)
    body = doc.element.body
    filled = {'date': 0, 'index': 0}
    for tb in _textboxes(body):
        kind = _classify(tb)
        if kind == 'date':
            _fill_date(tb, date)
            filled['date'] += 1 if date else 0
        elif kind == 'index':
            _size_index_box(tb, INDEX_BOX_H_PT)
            if _fill_index(tb, index, shorts, sizes):
                filled['index'] += 1
    doc.save(out_path)
    return filled

def _index_metrics(pdf_path):
    import fitz
    d = fitz.open(pdf_path)
    page = d[0]
    bottom, bullets = (0.0, 0)
    for b in page.get_text('dict')['blocks']:
        if b.get('type') != 0:
            continue
        for line in b['lines']:
            y0, y1 = (line['bbox'][1], line['bbox'][3])
            if y0 < INDEX_BOX_TOP_PT - 4 or y1 > 700:
                continue
            text = ''.join((sp['text'] for sp in line['spans'])).strip()
            if not text:
                continue
            bottom = max(bottom, y1)
            if text[0] in BULLET_GLYPHS:
                bullets += 1
    d.close()
    return (bottom, bullets)

def render_cover(workdir, date, index, shorts, progress=lambda s, p: None):
    os.makedirs(workdir, exist_ok=True)
    cover_docx = os.path.join(workdir, '_cover.docx')
    cover_pdf = os.path.join(workdir, '_cover.pdf')
    expected = len(index) + (1 + len(shorts) if shorts else 0)
    used, fits = (INDEX_SIZE_STEPS[0], False)
    for step, sizes in enumerate(INDEX_SIZE_STEPS):
        progress('Building cover page' + (' (fitting index)' if step else ''), 88)
        build_cover_docx(cover_docx, date, index, shorts, sizes)
        docx_to_pdf(cover_docx, cover_pdf)
        used = sizes
        bottom, bullets = _index_metrics(cover_pdf)
        fits = bottom <= INDEX_BOX_BOTTOM_PT and bullets >= expected
        if fits:
            break
    return (cover_pdf, cover_docx, used, fits)

def prepend_pdf(cover_pdf, body_pdf, out_pdf):
    import fitz
    tmp = out_pdf + '.cover.tmp'
    out = fitz.open()
    cov = fitz.open(cover_pdf)
    body = fitz.open(body_pdf)
    try:
        out.insert_pdf(cov, from_page=0, to_page=0)
        out.insert_pdf(body)
        out.save(tmp, garbage=3, deflate=True)
    finally:
        out.close()
        cov.close()
        body.close()
    os.replace(tmp, out_pdf)
    return out_pdf

def prepend_docx(cover_docx, body_docx, out_docx):
    from . import docx_tools as dt
    cover = Document(cover_docx)
    body = Document(body_docx)
    cbody = cover.element.body
    bbody = body.element.body
    seen = {}
    blocks = (qn('w:p'), qn('w:tbl'), qn('w:sdt'))
    _carry_styles(body, cover)
    first = next((e for e in bbody if e.tag in blocks), None)
    for el in [e for e in cbody if e.tag in blocks]:
        ppr = el.find(qn('w:pPr')) if el.tag == qn('w:p') else None
        sect = ppr.find(qn('w:sectPr')) if ppr is not None else None
        if sect is None:
            dt.copy_block_with_media(body, el, cover, before=first)
            continue
        bare = copy.deepcopy(el)
        bare.find(qn('w:pPr')).remove(bare.find(qn('w:pPr')).find(qn('w:sectPr')))
        new = dt.copy_block_with_media(body, bare, cover, before=first)
        carried = copy.deepcopy(sect)
        _carry_hf_parts(body, cover, carried, seen)
        new.find(qn('w:pPr')).append(carried)
    closing = copy.deepcopy(cbody.find(qn('w:sectPr')))
    for ref in [c for c in closing if c.tag in (qn('w:headerReference'), qn('w:footerReference'))]:
        closing.remove(ref)
    brk = parse_xml(f'<w:p {W_NS}><w:pPr></w:pPr></w:p>')
    brk.find(qn('w:pPr')).append(closing)
    if first is not None:
        first.addprevious(brk)
    else:
        bbody.append(brk)
    sects = list(bbody.iter(qn('w:sectPr')))
    for sp in sects[sects.index(closing) + 1:sects.index(closing) + 2]:
        typ = sp.find(qn('w:type'))
        if typ is not None and typ.get(qn('w:val')) == 'continuous':
            typ.set(qn('w:val'), 'nextPage')
    tmp = out_docx + '.cover.tmp'
    body.save(tmp)
    os.replace(tmp, out_docx)
    return out_docx
COV_PREFIX = 'cov_'
STYLE_ORDER = ['w:name', 'w:aliases', 'w:basedOn', 'w:next', 'w:link', 'w:autoRedefine', 'w:hidden', 'w:uiPriority', 'w:semiHidden', 'w:unhideWhenUsed', 'w:qFormat', 'w:locked', 'w:personal', 'w:personalCompose', 'w:personalReply', 'w:rsid', 'w:pPr', 'w:rPr', 'w:tblPr', 'w:trPr', 'w:tcPr', 'w:tblStylePr']
PPR_ORDER = ['w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange']
RPR_ORDER = ['w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath']

def _reorder(el, order):
    rank = {qn(t): i for i, t in enumerate(order)}
    kids = list(el)
    kids.sort(key=lambda c: rank.get(c.tag, len(order)))
    for c in kids:
        el.remove(c)
    for c in kids:
        el.append(c)

def _merge_under(props, defaults):
    have = {c.tag for c in props}
    for c in defaults:
        if c.tag not in have:
            props.append(copy.deepcopy(c))

def _carry_styles(dest_doc, src_doc):
    from docx.opc.constants import CONTENT_TYPE as CT
    from . import docx_tools as dt
    src_styles = src_doc.styles.element
    dst_styles = dest_doc.styles.element
    by_id = {st.get(qn('w:styleId')): st for st in src_styles.findall(qn('w:style'))}
    default_para = next((st.get(qn('w:styleId')) for st in src_styles.findall(qn('w:style')) if st.get(qn('w:type')) == 'paragraph' and st.get(qn('w:default')) == '1'), 'Normal')
    existing = {st.get(qn('w:styleId')) for st in dst_styles.findall(qn('w:style'))}
    roots = [src_doc.element.body]
    for part in src_doc.part.package.iter_parts():
        if part.content_type in (CT.WML_HEADER, CT.WML_FOOTER):
            roots.append(part.element)
    needed = set()
    for root in roots:
        for para in root.iter(qn('w:p')):
            ppr = para.find(qn('w:pPr'))
            if ppr is None:
                ppr = para.makeelement(qn('w:pPr'), {})
                para.insert(0, ppr)
            ps = ppr.find(qn('w:pStyle'))
            if ps is None:
                ps = ppr.makeelement(qn('w:pStyle'), {})
                ppr.insert(0, ps)
                sid = default_para
            else:
                sid = ps.get(qn('w:val'))
            if sid not in by_id:
                sid = default_para
            ps.set(qn('w:val'), COV_PREFIX + sid)
            needed.add(sid)
        for rs in root.iter(qn('w:rStyle')):
            sid = rs.get(qn('w:val'))
            if sid in by_id:
                rs.set(qn('w:val'), COV_PREFIX + sid)
                needed.add(sid)
    defaults = src_styles.find(qn('w:docDefaults'))
    ppr_def = rpr_def = None
    if defaults is not None:
        ppr_def = defaults.find(qn('w:pPrDefault') + '/' + qn('w:pPr'))
        rpr_def = defaults.find(qn('w:rPrDefault') + '/' + qn('w:rPr'))
    queue, done = (list(needed), set())
    while queue:
        sid = queue.pop()
        if sid in done or sid not in by_id:
            continue
        done.add(sid)
        st = copy.deepcopy(by_id[sid])
        st.set(qn('w:styleId'), COV_PREFIX + sid)
        if st.get(qn('w:default')) is not None:
            del st.attrib[qn('w:default')]
        st.set(qn('w:customStyle'), '1')
        name = st.find(qn('w:name'))
        if name is not None:
            name.set(qn('w:val'), COV_PREFIX + (name.get(qn('w:val')) or sid))
        for tag in ('w:link', 'w:next', 'w:qFormat', 'w:uiPriority', 'w:semiHidden', 'w:unhideWhenUsed', 'w:rsid', 'w:autoRedefine', 'w:aliases'):
            for e in st.findall(qn(tag)):
                st.remove(e)
        based = st.find(qn('w:basedOn'))
        if based is not None and based.get(qn('w:val')) in by_id:
            queue.append(based.get(qn('w:val')))
            based.set(qn('w:val'), COV_PREFIX + based.get(qn('w:val')))
        else:
            if based is not None:
                st.remove(based)
            if st.get(qn('w:type')) == 'paragraph' and ppr_def is not None:
                ppr = st.find(qn('w:pPr'))
                if ppr is None:
                    ppr = st.makeelement(qn('w:pPr'), {})
                    st.append(ppr)
                _merge_under(ppr, ppr_def)
                _reorder(ppr, PPR_ORDER)
            if rpr_def is not None:
                rpr = st.find(qn('w:rPr'))
                if rpr is None:
                    rpr = st.makeelement(qn('w:rPr'), {})
                    st.append(rpr)
                _merge_under(rpr, rpr_def)
                _reorder(rpr, RPR_ORDER)
            _reorder(st, STYLE_ORDER)
        for num in st.iter(qn('w:numId')):
            val = num.get(qn('w:val'))
            if val and val.isdigit():
                new = dt._copy_numbering_def(dest_doc, src_doc, int(val))
                if new is not None:
                    num.set(qn('w:val'), str(new))
        if COV_PREFIX + sid not in existing:
            dst_styles.append(st)
            existing.add(COV_PREFIX + sid)

def _carry_hf_parts(dest_doc, src_doc, sect_el, seen=None):
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part
    pkg = dest_doc.part.package
    taken = {str(p.partname) for p in pkg.iter_parts()}

    def fresh(template_name):
        stem, ext = template_name.rsplit('.', 1)
        stem = stem.rstrip('0123456789') or stem
        n = 1
        while f'{stem}{n}.{ext}' in taken:
            n += 1
        name = f'{stem}{n}.{ext}'
        taken.add(name)
        return PackURI(name)

    def clone(part, seen):
        if part.partname in seen:
            return seen[part.partname]
        new = Part(fresh(str(part.partname)), part.content_type, part.blob, pkg)
        seen[part.partname] = new
        for rel in list(part.rels.values()):
            if rel.is_external:
                new.rels.add_relationship(rel.reltype, rel.target_ref, rel.rId, True)
            else:
                target = clone(rel.target_part, seen)
                new.rels.add_relationship(rel.reltype, target, rel.rId)
        return new
    seen = {} if seen is None else seen
    for ref in list(sect_el):
        if ref.tag not in (qn('w:headerReference'), qn('w:footerReference')):
            continue
        try:
            rid = ref.get(qn('r:id'))
            part = src_doc.part.related_parts[rid]
            rtype = RT.HEADER if ref.tag == qn('w:headerReference') else RT.FOOTER
            new_rid = dest_doc.part.relate_to(clone(part, seen), rtype)
            ref.set(qn('r:id'), new_rid)
        except Exception:
            sect_el.remove(ref)

def attach_cover(raw_docx, body_pdf, body_docx, workdir, out_pdf, out_docx, date_in=None, index_in=None, shorts_in=None, progress=lambda s, p: None, notes=None):
    notes = notes if notes is not None else []
    date, index, shorts, source = resolve(raw_docx, date_in, index_in, shorts_in)
    if not index and (not shorts) and (not date):
        notes.append('No cover page: the file has no topic headings, no news table and no date line, and none were typed in.')
        return False
    cover_pdf, cover_docx, used, fits = render_cover(workdir, date, index, shorts, progress)
    prepend_pdf(cover_pdf, body_pdf, out_pdf)
    if body_docx and os.path.exists(body_docx):
        try:
            prepend_docx(cover_docx, body_docx, out_docx)
        except Exception as exc:
            notes.append(f'Cover added to the PDF only; the Word companion could not take it ({type(exc).__name__}: {exc}).')
    parts = [f"date {source['date']}" if date else "date NOT FOUND (no 'News In Shorts: <date>' title line) - the pill is left empty, type the date in the Date block", f"index {source['index']} ({len(index)})", f"shorts {source['shorts']} ({len(shorts)})"]
    step = INDEX_SIZE_STEPS.index(used)
    fit = '' if step == 0 else f'; index reduced to {used[0] // 2}pt to fit the box'
    if not fits:
        fit += '; the index is still too long for the box even at that size - Word hides the lines past the bottom, shorten the index'
    notes.append('Cover page added: ' + ', '.join(parts) + fit + '.')
    return True
