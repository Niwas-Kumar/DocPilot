import copy
import os
import re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from . import docx_tools as dt
from .mains_ab import typed_code
from .mains_ab_english import WORDS_FOR_MARKS, _fits_after
TEMPLATE = 'mains_qb_bilingual.docx'
WPS_TXBX = '{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}txbx'
WP_DOCPR = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr'
V_TEXTBOX = '{urn:schemas-microsoft-com:vml}textbox'
PAGES_FOR_MARKS = {10: 2, 15: 4, 20: 4}
DEFAULT_PAGES = 2
SERIES_DEFAULT = 'SRIJAN (PRELIMS + MAINS) 2027'
LANGS = {'Bilingual': ('hi', 'en'), 'English': ('en',), 'Hindi': ('hi',)}
LANG_NAME = {'hi': 'Hindi', 'en': 'English'}
LIST_HANGING = 357
HI_LINE_CHARS = 100
EN_LINE_CHARS = 89
HI_Q_RE = re.compile('^\\s*(?:प्रश्न|प्र\\.)\\s*\\.?\\s*(?P<n>\\d{1,3})\\s*[.)]?\\s*')
EN_Q_RE = re.compile('^\\s*Q(?:uestion)?\\s*(?P<dot>\\.\\s*)?(?P<n>\\d{1,3})(?!\\d)(?(dot)\\s*[.)]?|\\s*[.)])\\s*', re.I)
MARKS_RE = re.compile('\\s*\\(?\\s*(\\d{1,2})\\s*(?:अंक|M|Marks?)\\s*\\)?\\s*[.।]?\\s*$', re.I)
BARE_MARKS_RE = re.compile('(?<=[.?।)])\\s+(\\d{1,2})\\s*$')
CODE_RE = re.compile('\\b([A-Z]{2,5})\\s*[- ]?\\s*(\\d{3,5})\\b')

def _text(el):
    return ''.join((t.text or '' for t in el.iter(qn('w:t'))))

def _split_marks(text):
    t = dt.clean(text)
    m = MARKS_RE.search(t) or BARE_MARKS_RE.search(t)
    if not m:
        return (t, None)
    return (dt.clean(t[:m.start()]), int(m.group(1)))

def read_input(path):
    doc = Document(path)
    titles, qs = ([], {})
    for p in doc.paragraphs:
        t = dt.clean(p.text)
        if not t:
            continue
        m = HI_Q_RE.match(t)
        lang = 'hi' if m else None
        if not m:
            m = EN_Q_RE.match(t)
            lang = 'en' if m else None
        if not m:
            if not qs:
                titles.append(t)
            continue
        n = int(m.group('n'))
        stem, marks = _split_marks(t[m.end():])
        q = qs.setdefault(n, {'hi': None, 'en': None, 'marks': None})
        q[lang] = stem
        if marks and (not q['marks']):
            q['marks'] = marks
    return (titles, qs)

def marks_label(marks, lang):
    words = WORDS_FOR_MARKS.get(marks)
    if lang == 'hi':
        return f'({marks} अंक, {words} शब्द)' if words else f'({marks} अंक)'
    return f'({marks} Marks, {words} Words)' if words else f'({marks} Marks)'

def _set_runs(p_el, parts):
    runs = p_el.findall(qn('w:r'))
    src = next((r for r in runs if ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip()), runs[0] if runs else None)
    proto = copy.deepcopy(src) if src is not None else p_el.makeelement(qn('w:r'), {})
    for r in runs:
        p_el.remove(r)
    for c in list(proto):
        if c.tag != qn('w:rPr'):
            proto.remove(c)
    for part in parts:
        r = copy.deepcopy(proto)
        if part == '\t':
            r.append(r.makeelement(qn('w:tab'), {}))
        else:
            t = r.makeelement(qn('w:t'), {})
            t.text = part
            t.set(qn('xml:space'), 'preserve')
            r.append(t)
        p_el.append(r)
BOX_RIGHT_TAB = 8800
BOX_HI_SIZE = 20
BOX_EN_SIZE = 22

def _right_tab(p_el, pos):
    from docx.oxml import parse_xml
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:tabs')):
        ppr.remove(old)
    tabs = parse_xml(f'<w:tabs {NS_W}><w:tab w:val="right" w:pos="{pos}"/></w:tabs>')
    after = None
    for tag in ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd'):
        if ppr.find(qn(tag)) is not None:
            after = ppr.find(qn(tag))
    after.addnext(tabs) if after is not None else ppr.insert(0, tabs)

def _font_size(p_el, half_points):
    for rpr in p_el.iter(qn('w:rPr')):
        for tag in ('w:sz', 'w:szCs'):
            el = rpr.find(qn(tag))
            if el is None:
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set(qn('w:val'), str(half_points))

def _question_paras(proto, stem, label, width, number=None, right_tab=None, size=None):
    if right_tab or size:
        proto = copy.deepcopy(proto)
        if right_tab:
            _right_tab(proto, right_tab)
        if size:
            _font_size(proto, size)
    lead = [f'{number}.', '\t'] if number else []
    if label and _fits_after(stem, label, width):
        p = copy.deepcopy(proto)
        _set_runs(p, lead + [stem, '\t', label])
        return [p]
    p1 = copy.deepcopy(proto)
    _set_runs(p1, lead + [stem])
    if not label:
        return [p1]
    p2 = copy.deepcopy(proto)
    _set_runs(p2, ['\t', label] if not number else ['\t', '\t', label])
    sp = p2.find(qn('w:pPr') + '/' + qn('w:spacing')) if p2.find(qn('w:pPr')) is not None else None
    if sp is not None:
        sp.set(qn('w:before'), '0')
    return [p1, p2]

def _textboxes(el):
    out = []
    for tag in (WPS_TXBX, V_TEXTBOX):
        for tb in el.iter(tag):
            c = tb.find(qn('w:txbxContent'))
            if c is not None:
                out.append(c)
    return out

def _fill_question_page(qpara, n, q):
    for box in _textboxes(qpara):
        txt = dt.clean(_text(box))
        paras = box.findall(qn('w:p'))
        if txt.startswith('Q.'):
            _set_runs(paras[0], [f'Q. {n}'])
            continue
        if not paras or len(txt) < 20:
            continue
        hi_proto, en_proto = (paras[0], paras[-1])
        new = []
        if q['hi']:
            new += _question_paras(hi_proto, q['hi'], marks_label(q['marks'], 'hi') if q['marks'] else None, HI_LINE_CHARS, right_tab=BOX_RIGHT_TAB, size=BOX_HI_SIZE)
        if q['en']:
            new += _question_paras(en_proto, q['en'], marks_label(q['marks'], 'en') if q['marks'] else None, EN_LINE_CHARS, right_tab=BOX_RIGHT_TAB, size=BOX_EN_SIZE)
        if not q['hi'] and new:
            _no_space_before(new[0])
        for p in paras:
            box.remove(p)
        for p in new:
            box.append(p)

def _no_space_before(p_el):
    sp = p_el.find(qn('w:pPr') + '/' + qn('w:spacing')) if p_el.find(qn('w:pPr')) is not None else None
    if sp is not None:
        sp.set(qn('w:before'), '0')

def _hanging_indent(p_el, twips):
    ind = p_el.find(qn('w:pPr') + '/' + qn('w:ind')) if p_el.find(qn('w:pPr')) is not None else None
    if ind is None:
        return
    for a in ('w:firstLine', 'w:firstLineChars'):
        ind.attrib.pop(qn(a), None)
    ind.set(qn('w:hanging'), str(twips))
CODE_BOX_PT = 64
CODE_PT = 14

def _fit_code_box(root, code):
    em = sum((0.5 if c.isdigit() else 0.72 for c in code))
    pt = min(CODE_PT, int(CODE_BOX_PT / em * 2) / 2)
    if pt >= CODE_PT:
        return
    for box in root.iter(qn('w:txbxContent')):
        for p in box.iter(qn('w:p')):
            if _text(p).strip() != code:
                continue
            for r in p.iter(qn('w:r')):
                rpr = r.get_or_add_rPr()
                prev = None
                for tag in ('w:sz', 'w:szCs'):
                    sz = rpr.find(qn(tag))
                    if sz is None:
                        sz = OxmlElement(tag)
                        if prev is not None:
                            prev.addnext(sz)
                        else:
                            rpr.append(sz)
                    sz.set(qn('w:val'), str(int(pt * 2)))
                    prev = sz

def _replace_text(root, old, new):
    n = 0
    for p in root.iter(qn('w:p')):
        if next(p.iter(qn('w:txbxContent')), None) is not None:
            continue
        ts = list(p.iter(qn('w:t')))
        full = ''.join((t.text or '' for t in ts))
        if old not in full:
            continue
        start = full.index(old)
        pos, done = (0, False)
        for t in ts:
            s = t.text or ''
            a, b = (pos, pos + len(s))
            pos = b
            if b <= start or done:
                continue
            lo = max(0, start - a)
            hi = min(len(s), start + len(old) - a)
            if a <= start < b:
                t.text = s[:lo] + new + s[hi:]
            else:
                t.text = s[:lo] + s[hi:]
            t.set(qn('xml:space'), 'preserve')
            if b >= start + len(old):
                done = True
        n += 1
    return n

def _renumber_drawings(body):
    for i, dp in enumerate(body.iter(WP_DOCPR), start=1):
        dp.set('id', str(i))
NS_W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HEAD_FILL = 'DBE5F1'
COVER_FONT = 'Times New Roman'
BOX_W = 10460
BOX_IND = -560
EVALUATOR_PARAMS = ('Introduction Competence', 'Content Coverage', 'Conclusion Competence', 'Presentation & Structure', 'Language Proficiency')
INSTRUCTIONS = ('Write your details such as Name, contact No, Email Id, etc. in the space provided in the cover page.', 'Answer the questions in not more than the word limits indicated in the brackets at the end of the questions.', 'Attempt of a part / question shall be counted in sequential order.', 'Write legibly and neatly in ink.')

def _esc(t):
    from xml.sax.saxutils import escape
    return escape(t)

def _cell_p(text, *, bold=True, size=24, centre=False, bullet=False, after=0, line=276, before=60):
    jc = '<w:jc w:val="center"/>' if centre else '<w:jc w:val="both"/>'
    ind = '<w:ind w:left="360" w:hanging="300"/>' if bullet else ''
    rpr = f'''<w:rPr><w:rFonts w:ascii="{COVER_FONT}" w:hAnsi="{COVER_FONT}" w:cs="{COVER_FONT}"/>{('<w:b/><w:bCs/>' if bold else '')}<w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr>'''
    tabs = '<w:tabs><w:tab w:val="left" w:pos="360"/></w:tabs>' if bullet else ''
    runs = ''
    if bullet:
        runs += f'<w:r>{rpr}<w:t xml:space="preserve">•</w:t></w:r><w:r>{rpr}<w:tab/></w:r>'
    runs += f'<w:r>{rpr}<w:t xml:space="preserve">{_esc(text)}</w:t></w:r>'
    return f'<w:p><w:pPr>{tabs}<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/>{ind}{jc}</w:pPr>{runs}</w:p>'

def _tc(width, paras, *, fill=None, span=1, valign='center'):
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ''
    span_xml = f'<w:gridSpan w:val="{span}"/>' if span > 1 else ''
    return f'''<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{span_xml}{shd}<w:vAlign w:val="{valign}"/></w:tcPr>{''.join(paras)}</w:tc>'''

def _table(widths, rows, *, border_sz=4, inside=True, jc=None, heights=None):
    edges = ''.join((f'<w:{e} w:val="single" w:sz="{border_sz}" w:space="0" w:color="000000"/>' for e in ('top', 'left', 'bottom', 'right')))
    edges += ''.join((f'''<w:{e} w:val="{('single' if inside else 'nil')}" w:sz="4" w:space="0" w:color="000000"/>''' for e in ('insideH', 'insideV')))
    grid = ''.join((f'<w:gridCol w:w="{w}"/>' for w in widths))
    jc_xml = f'<w:jc w:val="{jc}"/>' if jc else ''
    heights = heights or [None] * len(rows)
    trs = ''
    for r, h in zip(rows, heights):
        hx = f'<w:trHeight w:val="{h}" w:hRule="atLeast"/>' if h else ''
        trs += f'<w:tr><w:trPr><w:cantSplit/>{hx}</w:trPr>{r}</w:tr>'
    return f'<w:tbl {NS_W}><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/>{jc_xml}<w:tblBorders>{edges}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{trs}</w:tbl>'
EVAL_W = (3200, 1900)
EVAL_HEAD_H = 440
EVAL_ROW_H = 480
INSTR_LINE = 360
LOWER_LEFT_W = 5110
LOWER_RIGHT_W = 5380
LOWER_BORDER_SZ = 16
LOWER_BOX_H = 8300

def _evaluator_table():
    w1, w2 = EVAL_W
    rows = [_tc(w1 + w2, [_cell_p('For Evaluator Only', centre=True, before=0)], fill=HEAD_FILL, span=2), _tc(w1, [_cell_p('Parameters', centre=True, before=0)], fill=HEAD_FILL) + _tc(w2, [_cell_p('(Rate out of 5)', centre=True, before=0)], fill=HEAD_FILL)]
    rows += [_tc(w1, [_cell_p(t, before=0)]) + _tc(w2, [_cell_p('', before=0)]) for t in EVALUATOR_PARAMS]
    return _table([w1, w2], rows, heights=[EVAL_HEAD_H, EVAL_HEAD_H] + [EVAL_ROW_H] * len(EVALUATOR_PARAMS))

def _instructions_table():
    w = sum(EVAL_W)
    rows = [_tc(w, [_cell_p('Instructions for Candidate', centre=True, size=22, before=0)], fill=HEAD_FILL), _tc(w, [_cell_p(t, bold=False, size=22, bullet=True, line=INSTR_LINE, before=0) for t in INSTRUCTIONS] + [_cell_p('', bold=False, size=22, before=0)], valign='top')]
    return _table([w], rows, heights=[EVAL_HEAD_H, None])

def _repair_cover(body, index_table, cover_end):
    from docx.oxml import parse_xml
    if 'Evaluator Only' in ''.join((t.text or '' for t in body.iter(qn('w:t')))):
        return False
    el = index_table.getnext()
    while el is not None and el is not cover_end:
        nxt = el.getnext()
        body.remove(el)
        el = nxt
    box = parse_xml(_table([LOWER_LEFT_W, LOWER_RIGHT_W], [_tc(LOWER_LEFT_W, ['<w:p/>', '<w:p/>'], valign='top') + _tc(LOWER_RIGHT_W, ['<w:p/>', '<w:p/>', '<w:p/>'], valign='top')], border_sz=LOWER_BORDER_SZ, inside=False, jc='center', heights=[LOWER_BOX_H]))
    index_table.addprevious(box)
    prev = box.getprevious()
    while prev is not None and prev.tag == qn('w:p') and (not ''.join((t.text or '' for t in prev.iter(qn('w:t')))).strip()) and (next(prev.iter(qn('w:drawing')), None) is None):
        gone, prev = (prev, prev.getprevious())
        body.remove(gone)
    left, right = box.findall('.//' + qn('w:tc'))
    for p in left.findall(qn('w:p')) + right.findall(qn('w:p')):
        p.append(parse_xml(f'<w:pPr {NS_W}><w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/></w:pPr>'))
    lp = left.findall(qn('w:p'))
    lp[0].addnext(index_table)
    rp = right.findall(qn('w:p'))
    _exact_line(rp[1], 440)
    rp[0].addnext(parse_xml(_evaluator_table()))
    rp[1].addnext(parse_xml(_instructions_table()))
    return True
COVER_BOTTOM_MARGIN = 700
WP_EXTENT = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent'
MC_ALT = '{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent'
WRITE_ON_LINES = ('Name:', 'Contact:', 'E-Mail ID:', 'Test Code:')
DETAIL_SPACE_BEFORE = 70
DETAIL_SPACE_AFTER = 50
DETAIL_DATE_AFTER = 200
BANNER_SERIES_PT = 20
BANNER_TEST_PT = 14
BANNER_SERIES_LINE = 620
BANNER_TEST_LINE = 500

def _ppr_insert(ppr, el, after_tags):
    after = None
    for tag in after_tags:
        if ppr.find(qn(tag)) is not None:
            after = ppr.find(qn(tag))
    after.addnext(el) if after is not None else ppr.insert(0, el)

def _rule_below(p_el, colour='000000'):
    from docx.oxml import parse_xml
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:pBdr')):
        ppr.remove(old)
    rule = f'w:val="single" w:sz="6" w:space="6" w:color="{colour}"'
    b = parse_xml(f'<w:pBdr {NS_W}><w:bottom {rule}/><w:between {rule}/></w:pBdr>')
    _ppr_insert(ppr, b, ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers'))

def _spacing(p_el, before, after):
    from docx.oxml import parse_xml
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:spacing')):
        ppr.remove(old)
    sp = parse_xml(f'<w:spacing {NS_W} w:before="{before}" w:after="{after}" w:line="240" w:lineRule="auto"/>')
    _ppr_insert(ppr, sp, ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid'))

def _exact_line(p_el, twips):
    from docx.oxml import parse_xml
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:spacing')):
        ppr.remove(old)
    sp = parse_xml(f'<w:spacing {NS_W} w:before="0" w:after="0" w:line="{twips}" w:lineRule="exact"/>')
    _ppr_insert(ppr, sp, ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr', 'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid'))

def _banner_para(text, font, pt, line):
    from docx.oxml import parse_xml
    half = pt * 2
    return parse_xml(f'<w:p {NS_W}><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="{HEAD_FILL}"/><w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/><w:ind w:left="-115" w:right="-115"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/><w:b/><w:bCs/><w:sz w:val="{half}"/><w:szCs w:val="{half}"/></w:rPr><w:t xml:space="preserve">{_esc(text)}</w:t></w:r></w:p>')

def _repair_details(details_tbl, series_line, test_line):
    for ext in list(details_tbl.iter(WP_EXTENT)):
        if int(ext.get('cx', 1)) < 36000 and int(ext.get('cy', 1)) < 36000:
            node = ext
            while node is not None and node.tag != MC_ALT and (node.tag != qn('w:drawing')):
                node = node.getparent()
            if node is not None and node.getparent() is not None:
                node.getparent().remove(node)
    rows = details_tbl.findall(qn('w:tr'))
    head = rows[0].find(qn('w:tc'))
    for p in head.findall(qn('w:p')):
        for alt in list(p.iter(MC_ALT)):
            if any(('DAILY TEST' in _text(b) or 'SRIJAN' in _text(b) or 'PRELIMS' in _text(b) for b in _textboxes(alt))):
                alt.getparent().remove(alt)
    head_paras = head.findall(qn('w:p'))
    for p in head_paras[2:]:
        if not dt.clean(_text(p)) and next(p.iter(qn('w:drawing')), None) is None:
            head.remove(p)
    head.append(_banner_para(series_line, 'Cambria', BANNER_SERIES_PT, BANNER_SERIES_LINE))
    head.append(_banner_para(test_line, 'Calibri', BANNER_TEST_PT, BANNER_TEST_LINE))
    trpr = rows[0].find(qn('w:trPr'))
    if trpr is not None:
        for h in trpr.findall(qn('w:trHeight')):
            trpr.remove(h)
    if len(rows) > 1:
        cells = rows[1].findall(qn('w:tc'))
        left = cells[0]
        for p in left.findall(qn('w:p')):
            if not dt.clean(_text(p)):
                left.remove(p)
        for p in left.findall(qn('w:p')):
            t = dt.clean(_text(p))
            _spacing(p, DETAIL_SPACE_BEFORE, DETAIL_DATE_AFTER if t.startswith('Date') else DETAIL_SPACE_AFTER)
            if t in WRITE_ON_LINES:
                _rule_below(p)
        if len(cells) > 1:
            right = cells[1]
            paras = right.findall(qn('w:p'))
            marks = next((p for p in paras if 'Marks' in _text(p)), None)
            evaluator = next((p for p in paras if 'Evaluator' in _text(p)), None)
            for p in paras:
                if p is not marks and p is not evaluator:
                    right.remove(p)
            if marks is not None and evaluator is not None:
                proto = copy.deepcopy(marks)
                for r in proto.findall(qn('w:r')):
                    proto.remove(r)
                blanks = [copy.deepcopy(proto) for _ in range(2)]
                for p in [marks] + blanks + [evaluator]:
                    _spacing(p, DETAIL_SPACE_BEFORE, DETAIL_SPACE_AFTER)
                marks.addnext(blanks[0])
                blanks[0].addnext(blanks[1])
                _rule_below(marks, colour='FFFFFF')
                _rule_below(blanks[0], colour='FFFFFF')
                _rule_below(blanks[1])
                for br in list(marks.iter(qn('w:br'))):
                    br.getparent().remove(br)

def _page_border(sect):
    from docx.oxml import parse_xml
    for old in sect.findall(qn('w:pgBorders')):
        sect.remove(old)
    edges = ''.join((f'<w:{e} w:val="single" w:sz="8" w:space="24" w:color="000000"/>' for e in ('top', 'left', 'bottom', 'right')))
    b = parse_xml(f'<w:pgBorders {NS_W} w:offsetFrom="page">{edges}</w:pgBorders>')
    after = None
    for tag in ('w:pgSz', 'w:pgMar', 'w:paperSrc'):
        if sect.find(qn(tag)) is not None:
            after = sect.find(qn(tag))
    after.addnext(b) if after is not None else sect.insert(0, b)

def build(input_path, out_path, details=None, notes=None, variant='Bilingual', progress=lambda s, p: None, cancelled=lambda: False):
    details = details or {}
    notes = notes if notes is not None else []
    langs = LANGS.get(variant, LANGS['Bilingual'])
    progress('Reading questions', 15)
    titles, qs = read_input(input_path)
    if len(langs) == 1:
        lang = langs[0]
        if qs and (not any((q[lang] for q in qs.values()))):
            raise ValueError(f'No {LANG_NAME[lang]} questions found (expected ' + ("'प्रश्न 1. ...'" if lang == 'hi' else "'Q1. ...'") + ' paragraphs).')
        missing = [n for n in sorted(qs) if not qs[n][lang]]
        if missing:
            raise ValueError(f"Question(s) {', '.join(map(str, missing))} have no {LANG_NAME[lang]} version in the file.")
        for q in qs.values():
            for other in ('hi', 'en'):
                if other != lang:
                    q[other] = None
    if not qs:
        raise ValueError("No questions found (expected 'प्रश्न 1. ...' and 'Q1. ...' paragraphs).")
    nums = sorted(qs)
    if nums != list(range(1, len(nums) + 1)):
        notes.append(f'Question numbers in the file are {nums} - they are renumbered 1..{len(nums)} in the booklet.')
    for n in nums:
        q = qs[n]
        if len(langs) == 2 and (not q['hi'] or not q['en']):
            notes.append(f"Question {n} has no {('Hindi' if not q['hi'] else 'English')} version in the file - only one language is printed.")
        if not q['marks']:
            notes.append(f'Question {n} has no marks typed - no marks label, {DEFAULT_PAGES} pages given.')
    questions = [qs[n] for n in nums]
    if cancelled():
        raise InterruptedError('stopped')
    progress('Filling the booklet', 45)
    doc = dt.open_template(TEMPLATE)
    body = doc.element.body
    blocks = list(body)

    def has_box_text(el, prefix):
        return any((dt.clean(_text(b)).startswith(prefix) for b in _textboxes(el)))
    q_paras = [el for el in blocks if el.tag == qn('w:p') and has_box_text(el, 'Q.')]
    if len(q_paras) < 2:
        raise ValueError('Template is missing its question pages.')
    q_first = blocks.index(q_paras[0])
    q2 = blocks.index(q_paras[1])
    proto_q, proto_break, proto_blank = (copy.deepcopy(blocks[q2]), copy.deepcopy(blocks[q2 + 1]), copy.deepcopy(blocks[q2 + 2]))
    list_start = next((i for i, el in enumerate(blocks) if i > q2 and el.tag == qn('w:p') and re.match('^\\s*1\\.', _text(el))))
    list_protos = blocks[list_start:]
    hi_list = copy.deepcopy(list_protos[0])
    en_list = copy.deepcopy(next((p for p in list_protos[1:] if p.tag == qn('w:p') and re.match('[A-Za-z]', _text(p).strip() or '-'))))
    gap_list = copy.deepcopy(next((p for p in list_protos[1:] if p.tag == qn('w:p') and (not _text(p).strip()))))
    en_list_numbered = copy.deepcopy(en_list)
    _hanging_indent(en_list_numbered, LIST_HANGING)
    tail = body.find(qn('w:sectPr'))
    code_m = typed_code(details.get('code'), ' '.join(titles)) or typed_code(' '.join(titles))
    code = ''.join(code_m) if code_m else None
    if details.get('code') and (not typed_code(details['code'])):
        notes.append(f"Test code '{details['code']}' is not a code like 'SDM 2760' - the file's code is used.")
    subject = details.get('subject') or next((t for t in titles[1:] if not t.startswith('(') and (not re.search('\\d', t))), None)
    total = sum((q['marks'] or 0 for q in questions))
    if details.get('marks'):
        if total and int(details['marks']) != total:
            notes.append(f"Total marks typed as {int(details['marks'])}; the questions add up to {total}.")
        total = int(details['marks'])
    series = details.get('series') or SERIES_DEFAULT
    if details.get('year'):
        series = re.sub('20\\d\\d\\s*$', details['year'], series) if re.search('20\\d\\d\\s*$', series) else f"{series} {details['year']}"
    cover = blocks[:blocks.index(next((el for el in blocks if el.tag == qn('w:p') and 'Overall Feedback' in _text(el))))]
    if cover and cover[0].tag == qn('w:p') and (not _text(cover[0]).strip()):
        _exact_line(cover[0], 20)
    for el in cover:
        if code:
            _replace_text(el, 'SDM2719', code)
            _fit_code_box(el, code)
        if total:
            _replace_text(el, 'Marks: 35', f'Marks: {total}')
        if details.get('time'):
            _replace_text(el, 'Time: 30 Min.', f"Time: {int(details['time'])} Min.")
    if not code:
        notes.append("No paper code like '(SDM 2719)' in the file - the cover keeps the template's code; type it in Test details.")
    if not details.get('time'):
        notes.append("Time on the cover left at the template's 30 Min. - type the time in Test details to change it.")
    idx = next((t for t in cover if t.tag == qn('w:tbl') and 'INDEX TABLE' in _text(t)))
    sect_paras = [el for el in blocks if el.tag == qn('w:p') and el.find(qn('w:pPr') + '/' + qn('w:sectPr')) is not None]
    cover_end = next((el for el in sect_paras if blocks.index(el) > blocks.index(idx)))
    if _repair_cover(body, idx, cover_end):
        details_tbl = next((t for t in cover if t.tag == qn('w:tbl') and 'Name:' in _text(t)))
        test_line = f'DAILY TEST: {subject.upper()}' if subject else 'DAILY TEST'
        _repair_details(details_tbl, series.upper(), test_line)
        mar = cover_end.find(qn('w:pPr') + '/' + qn('w:sectPr') + '/' + qn('w:pgMar'))
        if mar is not None:
            mar.set(qn('w:bottom'), str(COVER_BOTTOM_MARGIN))
    feedback_end = next((el for el in sect_paras if blocks.index(el) > blocks.index(cover_end)), None)
    if feedback_end is not None:
        _page_border(feedback_end.find(qn('w:pPr') + '/' + qn('w:sectPr')))
    rows = idx.findall(qn('w:tr'))
    num_rows = [r for r in rows if re.fullmatch('\\d+', dt.clean(_text(r)))]
    proto_row = copy.deepcopy(num_rows[-1])
    anchor_row = num_rows[0].getprevious()
    for r in num_rows:
        idx.remove(r)
    for i, q in enumerate(questions, start=1):
        r = copy.deepcopy(proto_row)
        cells = r.findall(qn('w:tc'))
        _set_runs(cells[0].find(qn('w:p')), [str(i)])
        anchor_row.addnext(r)
        anchor_row = r
    for el in blocks[q_first:]:
        if el is not tail:
            body.remove(el)
    for i, q in enumerate(questions, start=1):
        if cancelled():
            raise InterruptedError('stopped')
        if i > 1:
            tail.addprevious(copy.deepcopy(proto_break))
        qp = copy.deepcopy(proto_q)
        _fill_question_page(qp, i, q)
        tail.addprevious(qp)
        pages = PAGES_FOR_MARKS.get(q['marks'], DEFAULT_PAGES)
        for _ in range(pages - 1):
            tail.addprevious(copy.deepcopy(proto_break))
            tail.addprevious(copy.deepcopy(proto_blank))
    tail.addprevious(copy.deepcopy(proto_break))
    first = True
    for i, q in enumerate(questions, start=1):
        if not first:
            gap = copy.deepcopy(gap_list)
            _drop_page_break(gap)
            tail.addprevious(gap)
        if q['hi']:
            for k, p in enumerate(_question_paras(hi_list, q['hi'], marks_label(q['marks'], 'hi') if q['marks'] else None, HI_LINE_CHARS, number=i)):
                if not first or k:
                    _drop_page_break(p)
                tail.addprevious(p)
                first = False
        if q['en']:
            alone = not q['hi']
            for p in _question_paras(en_list_numbered if alone else en_list, q['en'], marks_label(q['marks'], 'en') if q['marks'] else None, EN_LINE_CHARS, number=i if alone else None):
                _drop_page_break(p)
                tail.addprevious(p)
                first = False
    _page_number_field(doc)
    _renumber_drawings(body)
    progress('Saving', 85)
    doc.save(out_path)
    return (out_path, len(questions), total)

def _page_number_field(doc):
    from docx.oxml import parse_xml
    from lxml import etree
    for sec in doc.sections:
        for hdr in (sec.header, sec.first_page_header):
            el = hdr._element
            for t in list(el.iter(qn('w:t'))):
                m = re.fullmatch('(\\s*)\\d{1,3}(\\s*)', t.text or '')
                if not m:
                    continue
                r = t.getparent()
                rpr = r.find(qn('w:rPr'))
                rpr_xml = etree.tostring(rpr).decode() if rpr is not None else ''

                def run(inner):
                    return f'<w:r>{rpr_xml}{inner}</w:r>'
                lead = run(f'<w:t xml:space="preserve">{m.group(1)}</w:t>') if m.group(1) else ''
                tail = ''.join((run('<w:tab/>') if ch == '\t' else run(f'<w:t xml:space="preserve">{ch}</w:t>') for ch in m.group(2)))
                xml = f'<w:p {NS_W}>{lead}' + run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText>') + run('<w:fldChar w:fldCharType="separate"/>') + run('<w:t>1</w:t>') + run('<w:fldChar w:fldCharType="end"/>') + f'{tail}</w:p>'
                for new in list(parse_xml(xml)):
                    r.addprevious(new)
                r.getparent().remove(r)

def _drop_page_break(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is not None:
        for pb in ppr.findall(qn('w:pageBreakBefore')):
            ppr.remove(pb)

def process(input_path, workdir, variant='Bilingual', progress=lambda s, p: None, cancelled=lambda: False, details=None, **kw):
    os.makedirs(workdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(input_path))[0]
    suffix = '' if variant not in ('English', 'Hindi') else f'_{variant}'
    out_path = os.path.join(workdir, f'{stem}_Question Booklet{suffix}.docx')
    notes = []
    _, n, total = build(input_path, out_path, details=details, notes=notes, variant=variant, progress=progress, cancelled=cancelled)
    progress('Making the PDF', 92)
    pdf = dt.make_pdf_companion(out_path, notes)
    if pdf:
        dt.restore_original_jpegs(out_path, pdf)
    progress('Done', 100)
    notes.insert(0, f'{n} question(s), {total} marks.')
    return (out_path, notes)
