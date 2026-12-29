import os
import re
from docx.oxml.ns import qn
from . import docx_tools as dt
TEMPLATE = 'mains_ab_hindi.docx'
Q_RE = re.compile('^\\s*(?:प्रश्न|प्र\\.|Q(?:uestion)?)\\s*\\.?\\s*(\\d{1,3})\\s*[.)]?\\s*', re.I)
SUPER_RE = re.compile('^\\s*\\(\\s*(?:सुपर\\s*प्रश्न|super\\s*question)\\s*\\)\\s*', re.I)
SUPER_WHY_RE = re.compile('^\\s*(?:सुपर\\s*प्रश्न\\s*क्य|why\\s+super\\s+question)', re.I)
SUPER_WHY_FILL = 'FAE3D4'
SUPER_BADGE = 'super_question.png'
SUPER_BADGE_CY = 1548000
SUPER_BADGE_X = 6604000
MARKS_ONLY_RE = re.compile('^\\s*\\(?\\s*(\\d{1,2})\\s*(?:अंक|M|marks?)?\\s*\\)?\\s*[।.]?\\s*$', re.I)
HEAD_WORDS = ('परिचय', 'मुख्य भाग', 'निष्कर्ष', 'आगे की राह', 'निकर्ष', 'introduction', 'body', 'conclusion', 'way forward')
EXAMPLE_RE = re.compile('^\\s*(उदाहरण|उदाहरणार्थ|for example|e\\.g\\.)', re.I)
DEMAND_RE = re.compile('(मुख्य\\s*माँग|मुख्य\\s*मांग|main\\s*demand)', re.I)
PYQ_RE = re.compile('(PYQ|विगत\\s*वर्ष)', re.I)
PYQ_HEADING = 'UPSC के विगत वर्षों के प्रश्न (PYQs)'
PYQ_FILL = 'D9EAD3'
PYQ_HEAD_COLOUR = 'C00000'
BOX_BORDER = '000000'
BUILD_COVER = True
COVER_BANNER_FILL = 'DEEAF6'
SYLLABUS_FILL = 'FFF2CC'
INDEX_HEADER_FILL = 'D9EAD3'
REMARK_COLOUR = 'C00000'
COVER_DISPLAY_FONT = 'Aptos Black'
COVER_TITLE_COLOUR = '920000'
BANNER_FONT, BANNER_HALF_PT, BANNER_COLOUR = ('Cambria', 50, 'C00000')
SERIES_DEFAULT = 'SRIJAN (Pre + Mains) 2027'
PH_TEST = '[TEST NAME]'
PH_SUBJECT = '[SUBJECT]'
PH_SYLLABUS = '[syllabus topic]'
PH_REMARK = '[remark]'
CODE_RE = re.compile('(?<![A-Za-z0-9])([A-Z]{2,5})\\s*[- ]?\\s*(\\d{3,5})(?!\\d)')
TYPED_CODE_RE = re.compile('\\s*([A-Z]{2,5})\\s*[- ]?\\s*(\\d{2,10})\\s*')

def typed_code(typed, found=''):
    m = TYPED_CODE_RE.fullmatch((typed or '').upper()) or CODE_RE.search((typed or '').upper())
    if m:
        return (m.group(1), m.group(2))
    digits = re.fullmatch('\\s*(\\d{2,10})\\s*', typed or '')
    if not digits:
        return None
    m = CODE_RE.search((found or '').upper())
    return (m.group(1) if m else 'SDM', digits.group(1))
STYLE_QUESTION = 'Questions'
STYLE_HEAD = 'AboveSpacing'
STYLE_BULLET = 'Bullet-1'
STYLE_EXAMPLE = 'Shadding'
STYLE_BODY = 'Normal-DK'
CHAR_BOX = 'Boxcolour'
STRAY_LABEL_RE = re.compile('^\\s*(उत्तर|answer)\\s*[:：]?\\s*$', re.I)
MARKS_HI_RE = re.compile('\\s*\\(?\\s*(\\d{1,2})\\s*(?:अंक|M|marks?)\\s*\\)?\\s*[।.]?\\s*$', re.I)
ANSWER_MARKS_HI_RE = re.compile('\\s*\\(\\s*(?:(?:उत्तर\\s*)?(\\d{2,3})\\s*शब्दों?\\s*(?:में|की)?[^)]*|Answer\\s+in\\s+(\\d{2,3})\\s+words?\\s*)\\)\\s*[।.]?\\s*(\\d{1,2})\\s*(?:अंक|M(?:arks?)?)?\\s*[।.]?\\s*$', re.I)
PYQ_MARKS_RE = re.compile('\\[\\s*\\d{1,2}\\s*Marks?\\b[^\\]]*\\]', re.I)
QUESTION_LINE_CHARS = 98
PYQ_LINE_CHARS = 92
PYQ_RIGHT_TAB = 8950
DIAGRAM_SCALE = 0.79
DIAGRAM_MAX_CX = 3384000
DIAGRAM_MAX_CY = 4320000
DIAGRAM_FRAME = '4472C4'
DIAGRAM_FRAME_W = 9525
DIAGRAM_MIN_CY = 1080000
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'

def _marks_label(marks, words=None):
    from .mains_ab_english import WORDS_FOR_MARKS
    words = words or WORDS_FOR_MARKS.get(marks)
    label = f'({marks} अंक, {words} शब्द)' if words else f'({marks} अंक)'
    return label.replace(' ', '\xa0')

def _bold_default(doc):
    st = doc.styles.element
    bold = False
    d = st.find(qn('w:docDefaults'))
    if d is not None and d.find('.//' + qn('w:b')) is not None:
        b = d.find('.//' + qn('w:b'))
        bold = b.get(qn('w:val')) not in ('0', 'false')
    for s_ in st.findall(qn('w:style')):
        if s_.get(qn('w:type')) == 'paragraph' and s_.get(qn('w:default')) == '1':
            b = s_.find(qn('w:rPr') + '/' + qn('w:b'))
            if b is not None:
                bold = b.get(qn('w:val')) not in ('0', 'false')
    return bold

def _materialize_bold(el, default_bold):
    for r in el.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        b = rpr.find(qn('w:b')) if rpr is not None else None
        off = b is not None and b.get(qn('w:val')) in ('0', 'false')
        on = b is not None and (not off) or (b is None and default_bold)
        if rpr is None:
            if not on:
                continue
            rpr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rpr)
        for tag in ('w:b', 'w:bCs'):
            for old in rpr.findall(qn(tag)):
                rpr.remove(old)
        if on:
            rs = rpr.find(qn('w:rStyle'))
            nb = rpr.makeelement(qn('w:b'), {})
            rs.addnext(nb) if rs is not None else rpr.insert(0, nb)

def _text(el):
    return ''.join((t.text or '' for t in el.iter(qn('w:t'))))

def _set_style(p_el, style_id):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    old = ppr.find(qn('w:pStyle'))
    if old is not None:
        ppr.remove(old)
    ps = ppr.makeelement(qn('w:pStyle'), {})
    ps.set(qn('w:val'), style_id)
    ppr.insert(0, ps)

def _clear_direct_formatting(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is not None:
        for tag in ('w:ind', 'w:spacing', 'w:jc', 'w:numPr', 'w:shd'):
            for el in ppr.findall(qn(tag)):
                ppr.remove(el)
    for rpr in p_el.iter(qn('w:rPr')):
        for tag in ('w:rFonts', 'w:sz', 'w:szCs', 'w:color', 'w:lang', 'w:highlight'):
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)

def _underline_to_box(p_el):
    for r in p_el.findall(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            continue
        u = rpr.find(qn('w:u'))
        if u is None:
            continue
        rpr.remove(u)
        old = rpr.find(qn('w:rStyle'))
        if old is not None:
            rpr.remove(old)
        rs = rpr.makeelement(qn('w:rStyle'), {})
        rs.set(qn('w:val'), CHAR_BOX)
        rpr.insert(0, rs)

def _cover_para(out, text, size, before, *, bold=True, colour=None, fill=None, font=None):
    from docx.oxml import parse_xml
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ''
    rfonts = f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="Nirmala UI"/>' if font else '<w:rFonts w:cs="Nirmala UI"/>'
    col = f'<w:color w:val="{colour}"/>' if colour else ''
    half = int(round(size * 2))
    p = parse_xml(f'''<w:p {ns}><w:pPr><w:pStyle w:val="Normal-DK"/>{shd}<w:jc w:val="center"/></w:pPr><w:r><w:rPr>{rfonts}{('<w:b/><w:bCs/>' if bold else '')}{col}<w:sz w:val="{half}"/><w:szCs w:val="{half}"/></w:rPr><w:t xml:space="preserve">{_esc(text)}</w:t></w:r></w:p>''')
    before.addprevious(p)
    return p

def _esc(s):
    from xml.sax.saxutils import escape
    return escape(s or '')

def _cover_table(out, before, cols, rows, *, header_fill=None, table_fill=None, borders=True, widths=None):
    from docx.oxml import parse_xml
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    widths = widths or [9137 // cols] * cols
    grid = ''.join((f'<w:gridCol w:w="{w}"/>' for w in widths))
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{table_fill}"/>' if table_fill else ''
    edges = ''.join((f'<w:{e} w:val="single" w:sz="8" w:space="0" w:color="{BOX_BORDER}"/>' for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')))
    borders_xml = f'<w:tblBorders>{edges}</w:tblBorders>' if borders else ''
    body = ''
    for r in range(rows):
        cells = ''
        for c in range(cols):
            fill = header_fill if header_fill and r == 0 else None
            cshd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else f'<w:shd w:val="clear" w:color="auto" w:fill="{table_fill}"/>' if table_fill else ''
            cells += f'<w:tc><w:tcPr><w:tcW w:w="{widths[c]}" w:type="dxa"/>{cshd}</w:tcPr><w:p><w:pPr><w:pStyle w:val="Normal-DK"/></w:pPr></w:p></w:tc>'
        body += f'<w:tr>{cells}</w:tr>'
    tbl = parse_xml(f'<w:tbl {ns}><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{shd}{borders_xml}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>')
    before.addprevious(tbl)
    from docx.table import Table
    return Table(tbl, out)

def _cell_write(cell, text, *, bold=False, centre=False, style='Normal-DK'):
    p = cell.paragraphs[0]
    _set_style(p._p, style)
    if centre:
        _centre(p._p)
    run = p.add_run(text)
    run.bold = bold
    return p

def _collect_questions(blocks):
    out = []
    for el in blocks:
        if el.tag != qn('w:p'):
            continue
        txt = SUPER_RE.sub('', dt.clean(_text(el)))
        m = Q_RE.match(txt)
        if m and len(txt) > 25:
            stem = dt.clean(txt[m.end():])
            mm = ANSWER_MARKS_HI_RE.search(stem)
            if mm:
                marks = int(mm.group(3))
            else:
                mm = MARKS_HI_RE.search(stem)
                marks = int(mm.group(1)) if mm else None
            out.append((dt.clean(stem[:mm.start()]) if mm else stem, marks))
    return out

def _paper_code(stem):
    m = CODE_RE.search(stem.upper())
    return f'({m.group(1)} {m.group(2)})' if m else '[PAPER CODE]'

def _code_only(text):
    return bool(CODE_RE.fullmatch(dt.clean(text or '').upper().strip('() ')))

def _read_cover(cover_blocks):
    got = {'test': None, 'subject': None, 'code': None, 'syllabus': [], 'remarks': []}
    lines = []
    for el in cover_blocks:
        if el.tag == qn('w:p'):
            t = dt.clean(_text(el))
            if t:
                lines.append(t)
            continue
        if el.tag != qn('w:tbl'):
            continue
        rows = el.findall(qn('w:tr'))
        first = dt.clean(_text(rows[0])) if rows else ''
        if first.lower().startswith('no'):
            for tr in rows[1:]:
                cells = tr.findall(qn('w:tc'))
                got['remarks'].append([p for p in cells[-1].findall(qn('w:p')) if dt.clean(_text(p))] if len(cells) >= 3 else [])
        elif len(rows) == 1:
            paras = [p for p in el.iter(qn('w:p')) if dt.clean(_text(p))]
            if paras and (re.match('^\\s*(पाठ्यक्रम|syllabus)\\s*:?\\s*$', dt.clean(_text(paras[0])), re.I) or _code_only(_text(paras[0]))):
                paras = paras[1:]
            if paras and (not got['syllabus']):
                got['syllabus'] = paras
    for ln in lines:
        m = CODE_RE.search(ln.upper())
        if m and (ln.strip().startswith('(') or _code_only(ln)):
            if got['code'] is None:
                got['code'] = f'({m.group(1)} {m.group(2)})'
        elif got['test'] is None and re.search('\\btest\\b|टेस्ट', ln, re.I):
            got['test'] = re.sub('0+(\\d)', '\\1', ln.upper())
        elif got['subject'] is None:
            got['subject'] = ln
    return got

def _plain_cell_para(p_el, default_bold, *, colour=None, bold=None):
    from .mains_ab_english import _set_run_props
    _clear_direct_formatting(p_el)
    _materialize_bold(p_el, default_bold)
    _set_style(p_el, STYLE_BODY)
    for r in p_el.findall(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is not None:
            for c in rpr.findall(qn('w:color')):
                rpr.remove(c)
        if colour or bold is not None:
            _set_run_props(r, colour=colour, bold=bold)

def _blank_first_header(out):
    hdr = out.sections[0].first_page_header
    els = list(hdr._element)
    for el in els[1:]:
        hdr._element.remove(el)
    if els:
        first = els[0]
        for c in list(first):
            if c.tag != qn('w:pPr'):
                first.remove(c)

def _build_cover(out, before, questions, stem, notes, proto=None, details=None, src=None, default_bold=False):
    import copy as _copy
    from docx.oxml import parse_xml
    from .mains_ab_english import _retext, series_line, _set_run_props
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    details = details or {}
    src = src or {'test': None, 'subject': None, 'code': None, 'syllabus': [], 'remarks': []}
    t = typed_code(details.get('code'), src['code'] or stem)
    code = f'({t[0]} {t[1]})' if t else src['code'] or _paper_code(stem)
    test = details.get('testname') or (f"DAILY TEST {int(details['testno'])}" if details.get('testno') else src['test'] or PH_TEST)
    subject = details.get('subject') or src['subject'] or PH_SUBJECT
    series = series_line(details)
    if proto:
        logo, gap1, gap2, p_series, p_test, p_subject, p_code = proto
        _retext(p_series, series)
        for r in p_series.findall(qn('w:r')):
            rpr = r.find(qn('w:rPr'))
            if rpr is not None:
                for tag in ('w:rFonts', 'w:sz', 'w:szCs'):
                    for old in rpr.findall(qn(tag)):
                        rpr.remove(old)
            _set_run_props(r, bold=True, colour=BANNER_COLOUR)
            rpr = r.find(qn('w:rPr'))
            rpr.insert(0, parse_xml(f'<w:rFonts {ns} w:ascii="{BANNER_FONT}" w:hAnsi="{BANNER_FONT}" w:cs="Nirmala UI"/>'))
            rpr.append(parse_xml(f'<w:sz {ns} w:val="{BANNER_HALF_PT}"/>'))
            rpr.append(parse_xml(f'<w:szCs {ns} w:val="{BANNER_HALF_PT}"/>'))
        _retext(p_test, test)
        _retext(p_subject, subject)
        _retext(p_code, code)
        for p in proto:
            before.addprevious(p)
    else:
        _cover_para(out, series, 36, before, colour=COVER_TITLE_COLOUR, fill=COVER_BANNER_FILL, font=COVER_DISPLAY_FONT)
        _cover_para(out, test, 28, before, fill=COVER_BANNER_FILL, font=COVER_DISPLAY_FONT)
        _cover_para(out, subject, 26, before, fill=COVER_BANNER_FILL, font=COVER_DISPLAY_FONT)
        _cover_para(out, code, 18, before)
    syl = _cover_table(out, before, 1, 1, table_fill=SYLLABUS_FILL, borders=True, widths=[9137])
    cell = syl.cell(0, 0)
    if src['syllabus']:
        first = cell.paragraphs[0]._p
        for p in src['syllabus']:
            new = _copy.deepcopy(p)
            _plain_cell_para(new, default_bold, bold=False)
            _set_style(new, STYLE_BULLET)
            first.addprevious(new)
        first.getparent().remove(first)
    else:
        _set_style(cell.paragraphs[0]._p, STYLE_BULLET)
        cell.paragraphs[0].add_run(PH_SYLLABUS).bold = True
    before.addprevious(parse_xml(f'<w:p {ns}><w:pPr><w:pStyle w:val="Normal-DK"/></w:pPr></w:p>'))
    idx = _cover_table(out, before, 3, len(questions) + 1, header_fill=INDEX_HEADER_FILL, widths=[1000, 6050, 2107])
    for c, head in enumerate(('No.', 'Question', 'Remark')):
        _cell_write(idx.cell(0, c), head, bold=True, centre=True)
    for i, (q, marks) in enumerate(questions, start=1):
        _cell_write(idx.cell(i, 0), f'Q{i}', bold=True, centre=True)
        p = _cell_write(idx.cell(i, 1), q)
        if marks:
            ppr = p._p.find(qn('w:pPr'))
            ps = ppr.find(qn('w:pStyle'))
            ps.addnext(parse_xml(f'<w:tabs {ns}><w:tab w:val="clear" w:pos="369"/><w:tab w:val="right" w:pos="5900"/></w:tabs>'))
            r = p.add_run(f'\t({marks} अंक)')
            r.bold = r.italic = True
        typed = src['remarks'][i - 1] if i - 1 < len(src['remarks']) else []
        rcell = idx.cell(i, 2)
        if typed:
            first = rcell.paragraphs[0]._p
            for k, p in enumerate(typed):
                new = _copy.deepcopy(p)
                _plain_cell_para(new, default_bold, colour=REMARK_COLOUR if k == 0 else None, bold=True if k == 0 else None)
                _centre(new)
                first.addprevious(new)
            first.getparent().remove(first)
        else:
            p = _cell_write(rcell, PH_REMARK, centre=True)
            for r in p._p.iter(qn('w:r')):
                _set_run_props(r, colour=REMARK_COLOUR)
    _blank_first_header(out)
    missing = [n for n, v in (('test name', test != PH_TEST), ('subject', subject != PH_SUBJECT)) if not v]
    if src['syllabus'] or src['remarks']:
        msg = "Cover page made from the raw file's own cover (title, syllabus, index)."
    else:
        msg = 'Cover page added with the question index filled in. The syllabus lines and the Remark column are not in the source file - they are marked [like this] for you to type over.'
    if missing:
        msg += ' Type the ' + ' and '.join(missing) + ' in Test details to fill the title band (left as [placeholders]).'
    if not details.get('series'):
        msg += f" Series banner: '{series}' (default) - type a series name to change it."
    notes.append(msg)

def _centre(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:jc')):
        ppr.remove(old)
    jc = ppr.makeelement(qn('w:jc'), {})
    jc.set(qn('w:val'), 'center')
    ppr.append(jc)

def _paint_box(tbl_el, fill=None):
    from docx.oxml import parse_xml
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    tblpr = tbl_el.find(qn('w:tblPr'))
    if tblpr is None:
        tblpr = tbl_el.makeelement(qn('w:tblPr'), {})
        tbl_el.insert(0, tblpr)
    for old in tblpr.findall(qn('w:tblBorders')):
        tblpr.remove(old)
    edges = ''.join((f'<w:{e} w:val="single" w:sz="8" w:space="0" w:color="{BOX_BORDER}"/>' for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')))
    tblpr.append(parse_xml(f'<w:tblBorders {ns}>{edges}</w:tblBorders>'))
    if fill:
        for tc in tbl_el.iter(qn('w:tc')):
            tcpr = tc.find(qn('w:tcPr'))
            if tcpr is None:
                tcpr = tc.makeelement(qn('w:tcPr'), {})
                tc.insert(0, tcpr)
            for old in tcpr.findall(qn('w:shd')):
                tcpr.remove(old)
            tcpr.append(parse_xml(f'<w:shd {ns} w:val="clear" w:color="auto" w:fill="{fill}"/>'))

def _retitle(p_el, text):
    runs = p_el.findall(qn('w:r'))
    if not runs:
        return
    keep = runs[0]
    for r in runs[1:]:
        p_el.remove(r)
    for t in keep.findall(qn('w:t')):
        keep.remove(t)
    for br in keep.findall(qn('w:br')):
        keep.remove(br)
    t = keep.makeelement(qn('w:t'), {})
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    keep.append(t)

def _strip_q_prefix(p_el):
    for r in p_el.findall(qn('w:r')):
        for t in r.findall(qn('w:t')):
            if not (t.text or '').strip():
                continue
            m = Q_RE.match(t.text)
            if m:
                t.text = t.text[m.end():]
                t.set(qn('xml:space'), 'preserve')
            return

def _strip_leading_space(p_el):
    for r in p_el.findall(qn('w:r')):
        for tab in r.findall(qn('w:tab')):
            r.remove(tab)
        ts = r.findall(qn('w:t'))
        txt = ''.join((t.text or '' for t in ts))
        if txt.strip():
            for t in ts:
                stripped = (t.text or '').lstrip()
                if stripped:
                    t.text = stripped
                    break
                t.text = ''
            return
        if r.find('.//' + qn('w:drawing')) is None:
            p_el.remove(r)

def _is_bulleted(p_el):
    ppr = p_el.find(qn('w:pPr'))
    return ppr is not None and ppr.find(qn('w:numPr')) is not None

def _stays_bold(p_el):
    saw_text = False
    for r in p_el.findall(qn('w:r')):
        if not ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip():
            continue
        saw_text = True
        rpr = r.find(qn('w:rPr'))
        b = rpr.find(qn('w:b')) if rpr is not None else None
        if b is not None and b.get(qn('w:val')) in ('0', 'false'):
            return False
    return saw_text

def _looks_like_heading(txt, style_name, p_el=None):
    t = dt.clean(txt)
    if not t or len(t) > 110:
        return False
    if style_name and style_name.lower().startswith('heading 3'):
        return True
    low = t.lower().rstrip(':： ')
    if any((low == w or low.startswith(w) for w in HEAD_WORDS)):
        return True
    if p_el is not None and (not _is_bulleted(p_el)) and (not EXAMPLE_RE.match(t)):
        return _stays_bold(p_el)
    return False

def _split_at_breaks(p_el, example_re=EXAMPLE_RE):
    import copy as _copy
    runs = p_el.findall(qn('w:r'))
    cut_at = br_run = None
    for ri, r in enumerate(runs):
        br = r.find(qn('w:br'))
        if br is None:
            continue
        after_in_run = ''
        seen = False
        for child in r:
            if child is br:
                seen = True
                continue
            if seen and child.tag == qn('w:t'):
                after_in_run += child.text or ''
        tail_text = after_in_run + ''.join((''.join((t.text or '' for t in rr.findall(qn('w:t')))) for rr in runs[ri + 1:]))
        if example_re.match(tail_text.lstrip()):
            cut_at, br_run = (ri + 1, r)
            if after_in_run.strip():
                cut_at = ri
            break
    if cut_at is None:
        return []
    for br in br_run.findall(qn('w:br')):
        br_run.remove(br)
    if not ''.join((t.text or '' for t in br_run.findall(qn('w:t')))).strip():
        p_el.remove(br_run)
    tail = p_el.makeelement(qn('w:p'), {})
    ppr = p_el.find(qn('w:pPr'))
    if ppr is not None:
        new_ppr = _copy.deepcopy(ppr)
        for npr in new_ppr.findall(qn('w:numPr')):
            new_ppr.remove(npr)
        tail.append(new_ppr)
    for r in runs[cut_at:]:
        if r.getparent() is p_el:
            p_el.remove(r)
            tail.append(r)
    p_el.addnext(tail)
    return [tail]

def _style_name_of(p_el, doc):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        return ''
    ps = ppr.find(qn('w:pStyle'))
    if ps is None:
        return ''
    sid = ps.get(qn('w:val'))
    try:
        node = doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]/w:name')
        return node[0].get(qn('w:val')) if node else sid
    except Exception:
        return sid

def _style_pyq(tbl, default_bold, heading=PYQ_HEADING):
    from docx.oxml import parse_xml
    from .mains_ab_english import _find_run, _tab_before, _set_run_props, _label_line, _plain_runs
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    _paint_box(tbl, fill=PYQ_FILL)
    for i, p in enumerate(list(tbl.iter(qn('w:p')))):
        _clear_direct_formatting(p)
        _set_style(p, STYLE_BODY)
        if i == 0:
            _retitle(p, heading)
            _plain_runs(p, keep=())
            for r in p.findall(qn('w:r')):
                _set_run_props(r, bold=True, colour=PYQ_HEAD_COLOUR)
            _centre(p)
            continue
        for r in p.findall(qn('w:r')):
            for tab in r.findall(qn('w:tab')):
                r.remove(tab)
            txt = ''.join((t.text or '' for t in r.findall(qn('w:t'))))
            if txt.strip():
                t0 = r.find(qn('w:t'))
                t0.text = (t0.text or '').lstrip()
                break
            p.remove(r)
        if not dt.clean(_text(p)):
            continue
        _plain_runs(p, keep=('i',))
        for r in p.findall(qn('w:r')):
            _set_run_props(r, bold=True)
        ppr = p.find(qn('w:pPr'))
        ppr.find(qn('w:pStyle')).addnext(parse_xml(f'<w:tabs {ns}><w:tab w:val="clear" w:pos="369"/><w:tab w:val="right" w:pos="{PYQ_RIGHT_TAB}"/></w:tabs>'))
        r = _find_run(p, PYQ_MARKS_RE)
        if r is not None:
            _tab_before(r)
            _set_run_props(r, bold=True, italic=True)
            _label_line(p, r, PYQ_LINE_CHARS)

def _add_badge(out, p_el):
    from docx.oxml import parse_xml
    from PIL import Image
    path = os.path.join(dt.TEMPLATES, SUPER_BADGE)
    if not os.path.exists(path):
        return False
    rid, _ = out.part.get_or_add_image(path)
    w, h = Image.open(path).size
    cy = SUPER_BADGE_CY
    cx = int(cy * w / h)
    pid = 7000 + len(list(out.element.body.iter(f'{{{WP_NS}}}docPr')))
    r = parse_xml(f'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251665408" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>{SUPER_BADGE_X}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{pid}" name="Super question {pid}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{pid}" name="{SUPER_BADGE}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')
    ppr = p_el.find(qn('w:pPr'))
    ppr.addnext(r) if ppr is not None else p_el.insert(0, r)
    return True

def _question(p_el, notes_state):
    from .mains_ab_english import _cut, _run, _label_line, _plain_runs
    sm = SUPER_RE.match(_text(p_el))
    if sm:
        _cut(p_el, head=sm.end())
    stamp = False
    for r in [r for r in p_el.findall(qn('w:r')) if r.find('.//' + qn('w:drawing')) is not None]:
        p_el.remove(r)
        stamp = True
    notes_state['super_now'] = bool(sm) or stamp
    _strip_q_prefix(p_el)
    marks = words = None
    mm = ANSWER_MARKS_HI_RE.search(_text(p_el))
    if mm:
        words, marks = (int(mm.group(1) or mm.group(2)), int(mm.group(3)))
    else:
        mm = MARKS_HI_RE.search(_text(p_el))
        if mm:
            marks = int(mm.group(1))
    if mm:
        _cut(p_el, tail=len(_text(p_el)) - mm.start())
    for r in reversed(p_el.findall(qn('w:r'))):
        if ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip():
            ts = r.findall(qn('w:t'))
            ts[-1].text = (ts[-1].text or '').rstrip()
            break
        p_el.remove(r)
    _clear_direct_formatting(p_el)
    _plain_runs(p_el, keep=())
    _set_style(p_el, STYLE_QUESTION)
    if not marks and notes_state.get('next_marks'):
        marks = notes_state.pop('next_marks')
    if marks:
        r = _run(_marks_label(marks, words), tab=True)
        p_el.append(r)
        _label_line(p_el, r, QUESTION_LINE_CHARS)
        notes_state['word_limits'] = True
    else:
        notes_state['no_marks'] += 1

def build(input_path, out_path, start_page=None, notes=None, details=None, progress=lambda s, p: None, cancelled=lambda: False):
    import copy as _copy
    from .mains_ab_english import _keep_together
    notes = notes if notes is not None else []
    progress('Reading source', 15)
    doc_in, blocks = dt.slice_blocks(input_path, start_page=start_page, cancelled=cancelled)
    dt.strip_sdt(doc_in)
    default_bold = _bold_default(doc_in)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Restyling answers', 55)
    out = dt.open_template(TEMPLATE)
    body = out.element.body
    head = [c for c in body if c.tag == qn('w:p')][:7]
    proto = [_copy.deepcopy(c) for c in head] if len(head) == 7 and next(head[0].iter(qn('w:drawing')), None) is not None else None
    dt.clear_body_keep_sections(out)
    tail = body.find(qn('w:sectPr'))
    if not BUILD_COVER:
        for tp in tail.findall(qn('w:titlePg')):
            tail.remove(tp)

    def is_q(el):
        if el.tag != qn('w:p'):
            return False
        t = SUPER_RE.sub('', dt.clean(_text(el)))
        return bool(Q_RE.match(t)) and len(t) > 25
    first_q = next((i for i, el in enumerate(blocks) if is_q(el)), 0)
    cover_blocks, blocks = (blocks[:first_q], blocks[first_q:])
    from .mains_ab_english import cover_like, cover_cut_note
    if not cover_like(cover_blocks):
        notes.append(cover_cut_note(cover_blocks, start_page))
        cover_blocks = []
    src = _read_cover(cover_blocks)
    marks_lines = {}
    for i, el in enumerate(blocks):
        if not is_q(el) or MARKS_HI_RE.search(SUPER_RE.sub('', dt.clean(_text(el)))) or ANSWER_MARKS_HI_RE.search(dt.clean(_text(el))):
            continue
        for nxt in blocks[i + 1:i + 3]:
            if nxt.tag != qn('w:p'):
                break
            t = dt.clean(_text(nxt))
            if not t:
                continue
            mm = MARKS_ONLY_RE.match(t)
            if mm:
                marks_lines[id(nxt)] = int(mm.group(1))
                marks_lines[id(el)] = int(mm.group(1))
            break
    pyq_heads = {dt.clean(_text(next(t.iter(qn('w:p'))))) for t in blocks if t.tag == qn('w:tbl') and next(t.iter(qn('w:p')), None) is not None and PYQ_RE.search(dt.clean(_text(next(t.iter(qn('w:p'))))))}
    pyq_heading = pyq_heads.pop() if len(pyq_heads) == 1 else PYQ_HEADING
    if BUILD_COVER:
        stems = _collect_questions(blocks)
        q_els = [el for el in blocks if is_q(el)]
        stems = [(q, m or marks_lines.get(id(e))) for (q, m), e in zip(stems, q_els)]
        if stems:
            _build_cover(out, tail, stems, os.path.splitext(os.path.basename(input_path))[0], notes, proto=proto, details=details, src=src, default_bold=default_bold)
    state = {'word_limits': False, 'no_marks': 0}
    seen_questions = 0
    split_examples = 0
    supers = 0
    for el in blocks:
        if cancelled():
            raise InterruptedError('stopped')
        if el.tag == qn('w:p') and id(el) in marks_lines and (not is_q(el)):
            continue
        if el.tag == qn('w:p') and STRAY_LABEL_RE.match(dt.clean(_text(el))):
            continue
        if el.tag == qn('w:p') and (not dt.clean(_text(el))) and (next(el.iter(qn('w:drawing')), None) is None):
            continue
        new = dt.copy_block_with_media(out, el, doc_in, before=tail)
        if new.tag == qn('w:tbl'):
            paras = list(new.iter(qn('w:p')))
            head_txt = dt.clean(_text(paras[0])) if paras else ''
            if PYQ_RE.search(head_txt):
                _style_pyq(new, default_bold, heading=pyq_heading)
                continue
            is_demand = bool(DEMAND_RE.search(head_txt))
            _paint_box(new, fill=SUPER_WHY_FILL if SUPER_WHY_RE.match(head_txt) else None)
            for i, p in enumerate(paras):
                bulleted = _is_bulleted(p)
                _strip_leading_space(p)
                _clear_direct_formatting(p)
                _materialize_bold(p, default_bold)
                _underline_to_box(p)
                if is_demand and i == 0:
                    _set_style(p, STYLE_BODY)
                    _centre(p)
                    for r in p.findall(qn('w:r')):
                        rpr = r.find(qn('w:rPr'))
                        if rpr is None:
                            rpr = r.makeelement(qn('w:rPr'), {})
                            r.insert(0, rpr)
                        if rpr.find(qn('w:b')) is None:
                            rpr.insert(0, rpr.makeelement(qn('w:b'), {}))
                elif is_demand and dt.clean(_text(p)):
                    _set_style(p, STYLE_BULLET)
                    for r in p.findall(qn('w:r')):
                        rpr = r.find(qn('w:rPr'))
                        if rpr is not None:
                            for b in rpr.findall(qn('w:b')):
                                rpr.remove(b)
                else:
                    _set_style(p, STYLE_BULLET if bulleted else STYLE_BODY)
            continue
        txt = _text(new)
        sname = _style_name_of(el, doc_in)
        if is_q(new):
            if id(el) in marks_lines:
                state['next_marks'] = marks_lines[id(el)]
            _question(new, state)
            if state.pop('super_now', False) and _add_badge(out, new):
                supers += 1
            seen_questions += 1
            continue
        extras = _split_at_breaks(new)
        split_examples += len(extras)
        bulleted = _is_bulleted(new)
        is_head = _looks_like_heading(txt, sname, new)
        _clear_direct_formatting(new)
        _materialize_bold(new, default_bold)
        _underline_to_box(new)
        if EXAMPLE_RE.match(dt.clean(txt)):
            _set_style(new, STYLE_EXAMPLE)
        elif is_head:
            _set_style(new, STYLE_HEAD)
        elif bulleted:
            _set_style(new, STYLE_BULLET)
        else:
            _set_style(new, STYLE_BODY)
        for extra in extras:
            _clear_direct_formatting(extra)
            _materialize_bold(extra, default_bold)
            _underline_to_box(extra)
            _set_style(extra, STYLE_EXAMPLE)
    if seen_questions == 0:
        raise ValueError("No questions found (expected paragraphs starting 'प्रश्न 1.' or 'Q1.'). Check the start page.")
    if state['word_limits']:
        notes.append('Word limits added from the marks (10 अंक = 150 शब्द, 15 अंक = 250 शब्द).')
    if state['no_marks']:
        notes.append(f"{state['no_marks']} question(s) had no marks typed after them - left without a marks label.")
    if supers:
        notes.append(f'{supers} Super Question(s) marked with the SUPER QUESTION stamp in the margin.')
    from .mains_ab_english import frame_diagrams, tidy_spacing, wrap_diagrams
    tidy_spacing(body)
    if wrap_diagrams(body, min_cy=DIAGRAM_MIN_CY, max_cx=DIAGRAM_MAX_CX, max_cy=DIAGRAM_MAX_CY, scale=DIAGRAM_SCALE):
        notes.append("Diagram(s) that had no text beside them (pasted inline or 'in front of text') set to wrap with the text.")
    framed = frame_diagrams(out, body, clean=True, trim=True, scale=DIAGRAM_SCALE, max_cx=DIAGRAM_MAX_CX, max_cy=DIAGRAM_MAX_CY, align_right=True, min_cy=DIAGRAM_MIN_CY)
    if framed:
        notes.append(f'{framed} diagram(s) cleaned, sized, framed and set at the right margin as in the published booklet.')
    if BUILD_COVER:
        from .mains_ab_english import start_answers
        start_answers(body)
    _keep_together(body, tail)
    progress('Saving', 90)
    out.save(out_path)
    return (out_path, seen_questions)

def process(input_path, workdir, variant='Hindi', start_page=None, progress=lambda s, p: None, cancelled=lambda: False, details=None, **kw):
    from .mains_ab_english import place_diagrams, check_question_pages
    os.makedirs(workdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(workdir, f'{stem}_Ans Booklet_{variant}.docx')
    notes = []
    _, n = build(input_path, out_path, start_page=start_page, notes=notes, details=details, progress=progress, cancelled=cancelled)
    progress('Placing diagrams', 92)
    place_diagrams(out_path, notes, cancelled=cancelled, cover=BUILD_COVER)
    progress('Making the PDF', 95)
    pdf = dt.make_pdf_companion(out_path, notes)
    if pdf:
        dt.restore_original_jpegs(out_path, pdf)
        dt.restore_full_resolution(out_path, pdf)
        try:
            check_question_pages(out_path, pdf, notes)
        except Exception:
            pass
        progress('Checking the format', 98)
        from . import mains_check
        mains_check.run(input_path, out_path, pdf, notes, lang='hi', cover=BUILD_COVER)
    progress('Done', 100)
    notes.insert(0, f'{n} question(s) formatted.')
    return (out_path, notes)
