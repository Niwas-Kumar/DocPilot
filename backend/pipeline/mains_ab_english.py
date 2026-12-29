import copy
import os
import re
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from . import docx_tools as dt
from .mains_ab import _text, _set_style, _clear_direct_formatting, _underline_to_box, _paint_box, _centre, _is_bulleted, _split_at_breaks, CODE_RE, typed_code
TEMPLATE = 'mains_ab_english.docx'
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
STYLE_QUESTION = '1Ques'
QUESTION_NUM_ID = '37'
STYLE_BODY = 'Normal-DK'
STYLE_BULLET = 'Bullet-1'
STYLE_EXAMPLE = 'Shading'
STYLE_PYQ = 'BoxQues'
STYLE_INDEX_Q = 'FEnglish'
PYQ_FILL = 'D9EAD3'
PYQ_HEAD_COLOUR = 'EE0000'
PYQ_HEADING = 'Related UPSC PYQs'
WORDS_COLOUR = 'C00000'
REMARK_COLOUR = '85200C'
SERIES_DEFAULT = 'SRIJAN (Pre + Mains) 2027'
QUESTION_LINE_CHARS = 96
PYQ_LINE_CHARS = 88
BODY_LINE_CHARS = 100
BODY_RIGHT_TAB = 9270
WORDS_FOR_MARKS = {10: 150, 15: 250, 20: 250}
Q_RE = re.compile('^\\s*(?:[0-9A-Za-z()/\\- ]{0,40}?\\s)?Q\\s*(?:\\.\\s*(\\d{1,3})(?!\\d)\\s*[.):]?|(\\d{1,3})\\s*[.):])\\s*')
MARKS_RE = re.compile('\\s*\\(?\\s*(\\d{1,2})\\s*M(?:arks?)?\\s*\\)?\\.?\\s*$', re.I)
ANSWER_MARKS_RE = re.compile('\\s*\\(\\s*Answer\\s+in\\s+(\\d{2,3})\\s+words?\\s*\\)\\s*\\.?\\s*(\\d{1,2})\\s*(?:M(?:arks?)?)?\\s*\\.?\\s*$', re.I)
EXAMPLE_RE = re.compile('^\\s*(eg\\b|e\\.g\\.|for example)', re.I)
DEMAND_RE = re.compile('core\\s*demand', re.I)
PYQ_RE = re.compile('PYQ', re.I)
SYLLABUS_RE = re.compile('^\\s*syllabus\\b', re.I)
SYLLABUS_NUM_ID = 4
WORDS_RE = re.compile('\\(\\s*Words?\\s*:\\s*\\d+\\s*\\)', re.I)
INDEX_MARKS_RE = re.compile('\\(\\s*\\d{1,2}\\s*Marks?\\s*\\)', re.I)
PYQ_MARKS_RE = re.compile('\\[\\s*\\d{1,2}\\s*Marks?\\b[^\\]]*\\]', re.I)

def _runs_text(p_el):
    return [(r, ''.join((t.text or '' for t in r.findall(qn('w:t'))))) for r in p_el.findall(qn('w:r'))]

def _highlight(r):
    rpr = r.find(qn('w:rPr'))
    h = rpr.find(qn('w:highlight')) if rpr is not None else None
    return h.get(qn('w:val')) if h is not None else None

def _drop_red(p_el):
    n = 0
    for r in p_el.findall(qn('w:r')):
        if _highlight(r) == 'red':
            p_el.remove(r)
            n += 1
    if n:
        runs = p_el.findall(qn('w:r'))
        while runs and (not _runs_text(p_el)[-1][1].strip()) and all((c.tag in {qn('w:rPr'), qn('w:t'), qn('w:br'), qn('w:tab')} for c in runs[-1])):
            p_el.remove(runs.pop())
    return n

def _is_empty(p_el):
    return not dt.clean(_text(p_el)) and p_el.find('.//' + qn('w:drawing')) is None and (p_el.find('.//' + qn('w:br')) is None)

def _drop_red_box(tbl):
    red = 0
    touched = set()
    for p in list(tbl.iter(qn('w:p'))):
        n = _drop_red(p)
        red += n
        if n:
            touched.update((a for a in p.iterancestors() if a.tag == qn('w:tbl')))
    for box in reversed(list(tbl.iter(qn('w:tbl')))):
        if box not in touched:
            continue
        has_text = any(((t.text or '').strip() for t in box.iter(qn('w:t'))))
        has_content = any((box.find('.//' + qn(tag)) is not None for tag in ('w:drawing', 'w:pict', 'w:object', 'm:oMath', 'w:sym', 'w:fldChar')))
        if not has_text and (not has_content):
            parent = box.getparent()
            if parent is not None:
                parent.remove(box)
    return red

def _cut(p_el, head=0, tail=0):
    ts = [t for t in p_el.iter(qn('w:t'))]
    for t in ts:
        if head <= 0:
            break
        s = t.text or ''
        take = min(head, len(s))
        t.text, head = (s[take:], head - take)
        t.set(qn('xml:space'), 'preserve')
    for t in reversed(ts):
        if tail <= 0:
            break
        s = t.text or ''
        take = min(tail, len(s))
        t.text, tail = (s[:len(s) - take], tail - take)
        t.set(qn('xml:space'), 'preserve')
    for r in p_el.findall(qn('w:r')):
        if not ''.join((t.text or '' for t in r.findall(qn('w:t')))) and len([c for c in r if c.tag != qn('w:rPr')]) == len(r.findall(qn('w:t'))):
            p_el.remove(r)

def _plain_runs(p_el, keep=('b', 'i')):
    for rpr in p_el.iter(qn('w:rPr')):
        if rpr.getparent().tag == qn('w:pPr'):
            continue
        for c in list(rpr):
            tag = c.tag.split('}')[1]
            if tag in ('b', 'bCs') and 'b' in keep:
                continue
            if tag in ('i', 'iCs') and 'i' in keep:
                continue
            if tag == 'rStyle':
                continue
            rpr.remove(c)

def _run(text, *, bold=False, italic=False, colour=None, tab=False):
    rpr = ('<w:b/><w:bCs/>' if bold else '') + ('<w:i/><w:iCs/>' if italic else '') + (f'<w:color w:val="{colour}"/>' if colour else '')
    from xml.sax.saxutils import escape
    return parse_xml(f"""<w:r {NS}><w:rPr>{rpr}</w:rPr>{('<w:tab/>' if tab else '')}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>""")

def _set_run_props(r, *, bold=None, italic=None, colour=None):
    rpr = r.find(qn('w:rPr'))
    if rpr is None:
        rpr = r.makeelement(qn('w:rPr'), {})
        r.insert(0, rpr)
    for flag, tags in ((bold, ('w:b', 'w:bCs')), (italic, ('w:i', 'w:iCs'))):
        if flag is None:
            continue
        for tag in tags:
            for old in rpr.findall(qn(tag)):
                rpr.remove(old)
            el = rpr.makeelement(qn(tag), {})
            if not flag:
                el.set(qn('w:val'), '0')
            rpr.append(el)
    if colour:
        for old in rpr.findall(qn('w:color')):
            rpr.remove(old)
        c = rpr.makeelement(qn('w:color'), {})
        c.set(qn('w:val'), colour)
        rpr.append(c)

def _tab_before(r):
    prev = r.getprevious()
    while prev is not None and prev.tag == qn('w:r') and (not ''.join((t.text or '' for t in prev.findall(qn('w:t')))).strip()):
        nxt = prev.getprevious()
        prev.getparent().remove(prev)
        prev = nxt
    if prev is not None and prev.tag == qn('w:r'):
        ts = prev.findall(qn('w:t'))
        if ts:
            ts[-1].text = (ts[-1].text or '').rstrip()
    for t in r.findall(qn('w:tab')):
        r.remove(t)
    first_t = r.find(qn('w:t'))
    if first_t is not None:
        first_t.text = (first_t.text or '').strip()
    tab = r.makeelement(qn('w:tab'), {})
    if first_t is not None:
        first_t.addprevious(tab)
    else:
        r.append(tab)

def _fits_after(text, label, width):
    line = 0
    for word in text.split():
        if line and line + 1 + len(word) > width:
            line = len(word)
        else:
            line += (1 if line else 0) + len(word)
    return line + 3 + len(label) <= width

def _label_line(p_el, label_run, width):
    body_text = dt.clean(''.join((t for r, t in _runs_text(p_el) if r is not label_run)))
    label = dt.clean(''.join((t.text or '' for t in label_run.findall(qn('w:t')))))
    if _fits_after(body_text, label, width):
        return None
    ppr = p_el.find(qn('w:pPr'))
    tabs = ppr.find(qn('w:tabs'))
    right_tab = tabs is not None and any((t.get(qn('w:val')) == 'right' for t in tabs.findall(qn('w:tab'))))
    line = parse_xml(f'''<w:p {NS}><w:pPr><w:pStyle w:val="{ppr.find(qn('w:pStyle')).get(qn('w:val'))}"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr><w:spacing w:before="0" w:after="0"/><w:ind w:left="0" w:firstLine="0"/>''' + ('' if right_tab else '<w:jc w:val="right"/>') + f'</w:pPr></w:p>')
    if right_tab:
        line.find(qn('w:pPr')).find(qn('w:numPr')).addnext(copy.deepcopy(tabs))
    label_run.getparent().remove(label_run)
    if not right_tab:
        for tab in label_run.findall(qn('w:tab')):
            label_run.remove(tab)
    for r in reversed(p_el.findall(qn('w:r'))):
        txt = ''.join((t.text or '' for t in r.findall(qn('w:t'))))
        if txt.strip() or r.find('.//' + qn('w:drawing')) is not None:
            for tab in r.findall(qn('w:tab')):
                if tab.getnext() is None or all((c.tag == qn('w:tab') for c in tab.itersiblings())):
                    r.remove(tab)
            ts = r.findall(qn('w:t'))
            if ts:
                ts[-1].text = (ts[-1].text or '').rstrip()
            break
        p_el.remove(r)
    line.append(label_run)
    p_el.addnext(line)
    return line

def _find_run(p_el, rx):
    full = ''.join((t for _, t in _runs_text(p_el)))
    m = rx.search(full)
    if not m:
        return None
    pos = 0
    first = None
    for r, t in _runs_text(p_el):
        if pos <= m.start() < pos + max(len(t), 1) and t:
            first = r
            break
        pos += len(t)
    if first is None:
        return None
    new = copy.deepcopy(first)
    for t in new.findall(qn('w:t')):
        new.remove(t)
    for c in list(new):
        if c.tag not in (qn('w:rPr'),):
            new.remove(c)
    tt = new.makeelement(qn('w:t'), {})
    tt.text = m.group(0)
    tt.set(qn('xml:space'), 'preserve')
    new.append(tt)
    before_len = m.start()
    cut_len = m.end() - m.start()
    seen = 0
    insert_after = None
    for r, t in _runs_text(p_el):
        start, end = (seen, seen + len(t))
        seen = end
        if end <= before_len:
            insert_after = r
            continue
        if start >= before_len + cut_len:
            continue
        a = max(before_len - start, 0)
        b = min(before_len + cut_len - start, len(t))
        ts = r.findall(qn('w:t'))
        joined = ''.join((x.text or '' for x in ts))
        keep_head, keep_tail = (joined[:a], joined[b:])
        for x in ts[1:]:
            r.remove(x)
        if ts:
            ts[0].text = keep_head
            ts[0].set(qn('xml:space'), 'preserve')
        if keep_head:
            insert_after = r
        if keep_tail:
            tail_r = copy.deepcopy(r)
            for x in tail_r.findall(qn('w:t')):
                x.text = keep_tail
            for c in list(tail_r):
                if c.tag not in (qn('w:rPr'), qn('w:t')):
                    tail_r.remove(c)
            r.addnext(tail_r)
    if insert_after is not None:
        insert_after.addnext(new)
    else:
        ppr = p_el.find(qn('w:pPr'))
        if ppr is not None:
            ppr.addnext(new)
        else:
            p_el.insert(0, new)
    for r, t in _runs_text(p_el):
        if r is not new and (not t) and all((c.tag in (qn('w:rPr'), qn('w:t')) for c in r)):
            p_el.remove(r)
    return new

def _new_para(style, *, jc=None):
    j = f'<w:jc w:val="{jc}"/>' if jc else ''
    return parse_xml(f'<w:p {NS}><w:pPr><w:pStyle w:val="{style}"/>{j}</w:pPr></w:p>')

def _retext(p_el, text):
    runs = p_el.findall(qn('w:r'))
    keep = runs[0]
    for r in runs[1:]:
        p_el.remove(r)
    for c in list(keep):
        if c.tag != qn('w:rPr'):
            keep.remove(c)
    t = keep.makeelement(qn('w:t'), {})
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    keep.append(t)

def series_line(details):
    from .prelims_ab import series_line as _shared
    return _shared(details, default=SERIES_DEFAULT)

def _cover_lines(head_paras, stem, details):
    lines = [dt.clean(_text(p)) for p in head_paras if dt.clean(_text(p))]
    code = None
    rest = []
    for ln in lines:
        m = CODE_RE.search(ln.upper())
        if m and (ln.strip().startswith('(') or code_only(ln)):
            if code is None:
                code = f'{m.group(1)} {m.group(2)}'
        else:
            rest.append(ln)
    test = rest[0] if rest else '[TEST NAME]'
    subject = rest[1] if len(rest) > 1 else '[SUBJECT]'
    if code is None:
        m = CODE_RE.search(stem.upper())
        code = f'{m.group(1)} {m.group(2)}' if m else '[PAPER CODE]'
    if details.get('testno'):
        n = int(details['testno'])
        if not rest:
            test = f'DAILY TEST {n}'
        else:
            test = re.sub('\\d+\\s*$', '', test).strip() + f' {n}' if re.search('\\d', test) else f'{test} {n}'
    if details.get('testname'):
        test = details['testname']
    if details.get('subject'):
        subject = details['subject']
    if details.get('code'):
        t = typed_code(details['code'], code)
        code = f'{t[0]} {t[1]}' if t else details['code']
    return (test.upper(), subject, code if code.startswith('[') else f'({code})')

def code_only(text):
    return bool(CODE_RE.fullmatch(dt.clean(text or '').upper().strip('() ')))

def empty_box(tbl):
    return not dt.clean(_text(tbl)) and (not any((el.tag in (qn('w:drawing'), qn('w:pict')) for el in tbl.iter())))

def _style_cover_table(tbl, syllabus_box=False):
    _paint_box(tbl)
    rows = tbl.findall(qn('w:tr'))
    first_p = next((p for p in tbl.iter(qn('w:p')) if dt.clean(_text(p))), None)
    head = dt.clean(_text(first_p)) if first_p is not None else ''
    kind = 'syllabus' if SYLLABUS_RE.match(head) else 'index' if head.lower().startswith('no') else 'syllabus' if len(rows) == 1 and syllabus_box and (first_p is not None) else 'other'
    if kind == 'syllabus' and (not SYLLABUS_RE.match(head)):
        if code_only(head):
            _retext(first_p, 'SYLLABUS')
        else:
            label = copy.deepcopy(first_p)
            ppr = label.find(qn('w:pPr'))
            if ppr is not None:
                for c in ppr.findall(qn('w:numPr')):
                    ppr.remove(c)
            _retext(label, 'SYLLABUS')
            first_p.addprevious(label)
            first_p = label
        for p in list(tbl.iter(qn('w:p'))):
            if p is not first_p and dt.clean(_text(p)) and (not _is_bulleted(p)):
                ppr = p.get_or_add_pPr()
                ps = ppr.find(qn('w:pStyle'))
                num = parse_xml(f'<w:numPr {NS}><w:ilvl w:val="0"/><w:numId w:val="{SYLLABUS_NUM_ID}"/></w:numPr>')
                if ps is not None:
                    ps.addnext(num)
                else:
                    ppr.insert(0, num)
    for ri, tr in enumerate(rows):
        for ci, tc in enumerate(tr.findall(qn('w:tc'))):
            tcpr = tc.find(qn('w:tcPr'))
            if tcpr is None:
                tcpr = tc.makeelement(qn('w:tcPr'), {})
                tc.insert(0, tcpr)
            for tag in ('w:tcMar', 'w:vAlign'):
                for old in tcpr.findall(qn(tag)):
                    tcpr.remove(old)
            tcpr.append(parse_xml(f'<w:tcMar {NS}>' + ''.join((f'<w:{e} w:w="100" w:type="dxa"/>' for e in ('top', 'left', 'bottom', 'right'))) + '</w:tcMar>'))
            for pi, p in enumerate(tc.findall(qn('w:p'))):
                bulleted = _is_bulleted(p)
                remark = kind == 'index' and ri > 0 and (ci == 2)
                if remark:
                    _strip_layout(p)
                else:
                    _clear_direct_formatting(p)
                _underline_to_box(p)
                if kind == 'syllabus' and bulleted:
                    _set_style(p, STYLE_BULLET)
                    continue
                if kind == 'index' and ri > 0 and (ci == 1):
                    _set_style(p, STYLE_INDEX_Q)
                    _plain_runs(p, keep=())
                    r = _find_run(p, INDEX_MARKS_RE)
                    if r is not None:
                        _tab_before(r)
                        _set_run_props(r, bold=True, italic=True)
                    continue
                _set_style(p, STYLE_BULLET if bulleted else STYLE_BODY)
                if ri == 0 or remark or (kind == 'syllabus' and pi == 0):
                    _centre(p)
    if kind == 'syllabus' and first_p is not None and SYLLABUS_RE.match(dt.clean(_text(first_p))):
        for r in first_p.findall(qn('w:r')):
            _set_run_props(r, bold=True)
    return kind

def cover_like(blocks, syllabus_re=None):
    lines = 0
    for el in blocks:
        if el.tag == qn('w:p'):
            t = dt.clean(_text(el))
            if not t:
                continue
            lines += 1
            if len(t) > 120 or lines > 8:
                return False
        elif el.tag == qn('w:tbl'):
            rows = el.findall(qn('w:tr'))
            head = dt.clean(_text(rows[0])) if rows else ''
            if head.lower().startswith('no'):
                continue
            if len(rows) == 1 and (not PYQ_RE.search(head)) and (not DEMAND_RE.search(head)):
                continue
            return False
    return True

def cover_cut_note(blocks, start_page):
    n = sum((1 for el in blocks if el.tag == qn('w:tbl') or dt.clean(_text(el))))
    where = f'Start page {start_page}' if start_page else 'The file'
    return f'{where} begins inside an answer: {n} paragraph(s) / box(es) before the first question are not a cover and were left out - check the Start page (leave it empty to start at question 1).'

def _question_list(blocks, is_q):
    out = []
    for el in blocks:
        if not is_q(el):
            continue
        t = dt.clean(_text(el))
        m = Q_RE.match(t)
        t = t[m.end():] if m else t
        marks = None
        mm = ANSWER_MARKS_RE.search(t)
        if mm:
            marks = int(mm.group(2))
        else:
            mm = MARKS_RE.search(t)
            marks = int(mm.group(1)) if mm else None
        out.append((dt.clean(t[:mm.start()]) if mm else t, marks))
    return out

def _made_syllabus(out, before):
    from .mains_ab import _cover_table, _cell_write, PH_SYLLABUS
    tbl = _cover_table(out, before, 1, 1, widths=[9360])
    cell = tbl.cell(0, 0)
    _cell_write(cell, 'SYLLABUS', bold=True)
    p = cell.add_paragraph()
    p._p.get_or_add_pPr().append(parse_xml(f'<w:numPr {NS}><w:ilvl w:val="0"/><w:numId w:val="{SYLLABUS_NUM_ID}"/></w:numPr>'))
    p.add_run(PH_SYLLABUS).bold = True
    tcpr = tbl._tbl.find(qn('w:tr')).find(qn('w:tc')).find(qn('w:tcPr'))
    tcpr.append(parse_xml(f'<w:shd {NS} w:val="clear" w:color="auto" w:fill="FFF2CC"/>'))
    _style_cover_table(tbl._tbl)
    before.addprevious(_new_para(STYLE_BODY))

def _made_index(out, before, questions):
    from .mains_ab import _cover_table, _cell_write, PH_REMARK, INDEX_HEADER_FILL
    tbl = _cover_table(out, before, 3, len(questions) + 1, widths=[700, 6770, 1800], header_fill=INDEX_HEADER_FILL)
    for c, head in enumerate(('No.', 'Question', 'Remark')):
        _cell_write(tbl.cell(0, c), head, bold=True)
    for i, (q, marks) in enumerate(questions, start=1):
        _cell_write(tbl.cell(i, 0), f'Q{i}')
        _cell_write(tbl.cell(i, 1), q + (f' ({marks} Marks)' if marks else ''))
        for r in _cell_write(tbl.cell(i, 2), PH_REMARK)._p.iter(qn('w:r')):
            _set_run_props(r, colour=REMARK_COLOUR)
    _style_cover_table(tbl._tbl)
    before.addprevious(_new_para(STYLE_BODY))

def _strip_layout(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is not None:
        for tag in ('w:ind', 'w:spacing', 'w:jc', 'w:numPr', 'w:shd'):
            for el in ppr.findall(qn(tag)):
                ppr.remove(el)
    for rpr in p_el.iter(qn('w:rPr')):
        for tag in ('w:rFonts', 'w:sz', 'w:szCs', 'w:lang', 'w:highlight'):
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)

def _style_box(tbl, notes_state):
    paras = list(tbl.iter(qn('w:p')))
    head = dt.clean(_text(paras[0])) if paras else ''
    if PYQ_RE.search(head):
        _paint_box(tbl, fill=PYQ_FILL)
        for i, p in enumerate(paras):
            _clear_direct_formatting(p)
            _underline_to_box(p)
            _set_style(p, STYLE_PYQ)
            if i == 0:
                _retext(p, PYQ_HEADING)
                _plain_runs(p, keep=())
                for r in p.findall(qn('w:r')):
                    _set_run_props(r, colour=PYQ_HEAD_COLOUR)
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
            _plain_runs(p, keep=('i',))
            r = _find_run(p, PYQ_MARKS_RE)
            if r is not None:
                _tab_before(r)
                _set_run_props(r, italic=True)
                _label_line(p, r, PYQ_LINE_CHARS)
        return
    _paint_box(tbl)
    is_demand = bool(DEMAND_RE.search(head))
    for i, p in enumerate(paras):
        bulleted = _is_bulleted(p)
        _clear_direct_formatting(p)
        _underline_to_box(p)
        _set_style(p, STYLE_BULLET if bulleted else STYLE_BODY)
        if i == 0 and is_demand:
            _centre(p)

def _question(p_el, notes_state):
    txt = _text(p_el)
    m = Q_RE.match(txt)
    if m:
        _cut(p_el, head=m.end())
    marks = words = None
    mm = ANSWER_MARKS_RE.search(_text(p_el))
    if mm:
        words, marks = (int(mm.group(1)), int(mm.group(2)))
    else:
        mm = MARKS_RE.search(_text(p_el))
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
    ppr = p_el.find(qn('w:pPr'))
    ppr.find(qn('w:pStyle')).addnext(parse_xml(f'<w:numPr {NS}><w:ilvl w:val="0"/><w:numId w:val="{QUESTION_NUM_ID}"/></w:numPr>'))
    if marks:
        words = words or WORDS_FOR_MARKS.get(marks)
        label = f'({marks} Marks, {words} Words)' if words else f'({marks} Marks)'
        label = label.replace(' ', '\xa0')
        r = _run(label, tab=True)
        p_el.append(r)
        _label_line(p_el, r, QUESTION_LINE_CHARS)
        if words:
            notes_state['word_limits'] = True
    else:
        notes_state['no_marks'] += 1

def _take_words(p_el):
    r = _find_run(p_el, WORDS_RE)
    if r is None:
        return None
    label = ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip()
    nxt = r.getnext()
    p_el.remove(r)
    while nxt is not None:
        after = nxt.getnext()
        if nxt.tag == qn('w:r') and (not ''.join((t.text or '' for t in nxt.findall(qn('w:t')))).strip()) and (nxt.find('.//' + qn('w:drawing')) is None):
            p_el.remove(nxt)
        nxt = after
    for r2 in reversed(p_el.findall(qn('w:r'))):
        if ''.join((t.text or '' for t in r2.findall(qn('w:t')))).strip() or r2.find('.//' + qn('w:drawing')) is not None:
            ts = r2.findall(qn('w:t'))
            if ts:
                joined = ''.join((t.text or '' for t in ts)).rstrip()
                ts[0].text = joined
                ts[0].set(qn('xml:space'), 'preserve')
                for t in ts[1:]:
                    r2.remove(t)
                for tab in r2.findall(qn('w:tab')):
                    r2.remove(tab)
            break
        p_el.remove(r2)
    return label

def _put_words(p_el, label):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for old in ppr.findall(qn('w:tabs')) + ppr.findall(qn('w:widowControl')):
        ppr.remove(old)
    anchor = ppr.find(qn('w:pStyle'))
    extra = parse_xml(f'<w:tabs {NS}><w:tab w:val="clear" w:pos="369"/><w:tab w:val="right" w:pos="{BODY_RIGHT_TAB}"/></w:tabs>')
    widow = parse_xml(f'<w:widowControl {NS}/>')
    for el in (widow, extra):
        if anchor is not None:
            anchor.addnext(el)
        else:
            ppr.insert(0, el)
    ppr.remove(extra)
    widow.addnext(extra)
    text = dt.clean(_text(p_el))
    if text and (not _fits_after(text, label, BODY_LINE_CHARS)):
        p_el.append(parse_xml(f'<w:r {NS}><w:br/></w:r>'))
    p_el.append(_run(label.replace(' ', '\xa0'), bold=True, italic=True, colour=WORDS_COLOUR, tab=True))

def _ppr(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    return ppr

def _keep_next(p_el):
    ppr = _ppr(p_el)
    if ppr.find(qn('w:keepNext')) is None:
        ps = ppr.find(qn('w:pStyle'))
        keep = ppr.makeelement(qn('w:keepNext'), {})
        ps.addnext(keep) if ps is not None else ppr.insert(0, keep)

def _keep_lines(p_el):
    ppr = _ppr(p_el)
    if ppr.find(qn('w:keepLines')) is None:
        k = ppr.makeelement(qn('w:keepLines'), {})
        prev = ppr.find(qn('w:keepNext'))
        if prev is None:
            prev = ppr.find(qn('w:pStyle'))
        prev.addnext(k) if prev is not None else ppr.insert(0, k)

def _widow_control(p_el):
    ppr = _ppr(p_el)
    for old in ppr.findall(qn('w:widowControl')):
        ppr.remove(old)
    w = ppr.makeelement(qn('w:widowControl'), {})
    anchor = None
    for tag in ('w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore'):
        if ppr.find(qn(tag)) is not None:
            anchor = ppr.find(qn(tag))
    anchor.addnext(w) if anchor is not None else ppr.insert(0, w)
QUESTION_STYLES = (STYLE_QUESTION, 'Questions')
HEAD_STYLES = ('AboveSpacing',)
NOT_HEAD_STYLES = (STYLE_BULLET, STYLE_EXAMPLE, 'Shadding') + QUESTION_STYLES

def _is_question(el):
    if el.tag != qn('w:p'):
        return False
    ps = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
    return ps is not None and ps.get(qn('w:val')) in QUESTION_STYLES

def _answer_start(q_el):
    el = q_el.getnext()
    while el is not None:
        if el.tag == qn('w:p') and (not _is_question(el)) and dt.clean(_text(el)) and (not _is_heading_para(el)):
            return el
        if el.tag == qn('w:sectPr'):
            return None
        el = el.getnext()
    return None

def end_cover(tail):
    prev = tail.getprevious()
    while prev is not None and prev.tag == qn('w:p') and _blank(prev):
        nxt = prev.getprevious()
        prev.getparent().remove(prev)
        prev = nxt

def start_answers(body):
    q = next((el for el in body if _is_question(el)), None)
    if q is None:
        return
    ppr = _ppr(q)
    if ppr.find(qn('w:pageBreakBefore')) is None:
        anchor = None
        for tag in ('w:pStyle', 'w:keepNext', 'w:keepLines'):
            if ppr.find(qn(tag)) is not None:
                anchor = ppr.find(qn(tag))
        el = ppr.makeelement(qn('w:pageBreakBefore'), {})
        anchor.addnext(el) if anchor is not None else ppr.insert(0, el)

def _keep_together(body, tail):

    def add(ppr_or_trpr, tag):
        for old in ppr_or_trpr.findall(qn(tag)):
            ppr_or_trpr.remove(old)
        ppr_or_trpr.insert(0, ppr_or_trpr.makeelement(qn(tag), {}))
    for el in body:
        if el.tag == qn('w:tbl'):
            rows = el.findall(qn('w:tr'))
            splits = is_content_table(el) and len(rows) >= 3
            for ri, tr in enumerate(rows):
                trpr = tr.find(qn('w:trPr'))
                if trpr is None:
                    trpr = tr.makeelement(qn('w:trPr'), {})
                    tc = tr.find(qn('w:tc'))
                    tc.addprevious(trpr) if tc is not None else tr.insert(0, trpr)
                add(trpr, 'w:cantSplit')
                if splits and ri == 0:
                    for old in trpr.findall(qn('w:tblHeader')):
                        trpr.remove(old)
                    trpr.append(trpr.makeelement(qn('w:tblHeader'), {}))
                if ri == len(rows) - 1 or (splits and ri > 0):
                    continue
                for p in tr.iter(qn('w:p')):
                    _keep_next(p)
        elif el.tag == qn('w:p') and _is_heading_para(el):
            _keep_next(el)
    for q in [el for el in body if _is_question(el)]:
        first = _answer_start(q)
        if first is None:
            continue
        el = q
        while el is not None and el is not first:
            if el.tag == qn('w:p'):
                _keep_next(el)
                if _is_question(el):
                    _keep_lines(el)
            elif el.tag == qn('w:tbl'):
                for p in el.iter(qn('w:p')):
                    _keep_next(p)
            el = el.getnext()
        _widow_control(first)
GAP_BEFORE_TABLE = 80
GAP_AFTER_TABLE = 120
BOX_HEAD_AFTER = 40
GAP_BETWEEN_BOXES = 200
SECTION_GAP = 300
CELL_PAD_TB = 60
CELL_PAD_LR = 100
TABLE_LINE = 240
PUNCT_ONLY_RE = re.compile('^[\\s.,;:\'\\"\\-–—•·।]+$')
_AFTER_SPACING = ('w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
_AFTER_JC = _AFTER_SPACING[5:]

def _ppr_put(ppr, el, after_tags):
    for tag in after_tags:
        nxt = ppr.find(qn(tag))
        if nxt is not None:
            nxt.addprevious(el)
            return
    ppr.append(el)

def _set_spacing(p_el, before=None, after=None, line=None, at_least=True):
    ppr = _ppr(p_el)
    sp = ppr.find(qn('w:spacing'))
    if sp is None:
        sp = ppr.makeelement(qn('w:spacing'), {})
        _ppr_put(ppr, sp, _AFTER_SPACING)
    for key, val in (('w:before', before), ('w:after', after)):
        if val is None:
            continue
        old = sp.get(qn(key))
        if at_least and old is not None and old.isdigit() and (int(old) >= val):
            continue
        sp.set(qn(key), str(val))
        if key == 'w:before':
            sp.attrib.pop(qn('w:beforeAutospacing'), None)
        else:
            sp.attrib.pop(qn('w:afterAutospacing'), None)
    if line is not None:
        sp.set(qn('w:line'), str(line))
        sp.set(qn('w:lineRule'), 'auto')

def _align_left(p_el):
    ppr = _ppr(p_el)
    jc = ppr.find(qn('w:jc'))
    if jc is not None and jc.get(qn('w:val')) in ('center', 'right', 'end'):
        return
    if jc is None:
        jc = ppr.makeelement(qn('w:jc'), {})
        _ppr_put(ppr, jc, _AFTER_JC)
    jc.set(qn('w:val'), 'left')

def is_content_table(tbl):
    grid = tbl.find(qn('w:tblGrid'))
    cols = len(grid.findall(qn('w:gridCol'))) if grid is not None else 0
    if cols < 2:
        tr = tbl.find(qn('w:tr'))
        cols = len(tr.findall(qn('w:tc'))) if tr is not None else 0
    return cols >= 2

def _blank(p_el):
    if p_el.find(qn('w:pPr') + '/' + qn('w:sectPr')) is not None:
        return False
    if p_el.find('.//' + qn('w:drawing')) is not None or p_el.find('.//' + qn('w:pict')) is not None or p_el.find('.//' + qn('w:object')) is not None:
        return False
    for br in p_el.iter(qn('w:br')):
        if br.get(qn('w:type')) == 'page':
            return False
    txt = dt.clean(_text(p_el))
    return not txt or bool(PUNCT_ONLY_RE.match(txt))

def _cell_pad(tc):
    tcpr = tc.find(qn('w:tcPr'))
    if tcpr is None:
        tcpr = tc.makeelement(qn('w:tcPr'), {})
        tc.insert(0, tcpr)
    for old in tcpr.findall(qn('w:tcMar')):
        tcpr.remove(old)
    mar = parse_xml(f'<w:tcMar {NS}><w:top w:w="{CELL_PAD_TB}" w:type="dxa"/><w:left w:w="{CELL_PAD_LR}" w:type="dxa"/><w:bottom w:w="{CELL_PAD_TB}" w:type="dxa"/><w:right w:w="{CELL_PAD_LR}" w:type="dxa"/></w:tcMar>')
    nxt = next((tcpr.find(qn(t)) for t in ('w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark') if tcpr.find(qn(t)) is not None), None)
    nxt.addprevious(mar) if nxt is not None else tcpr.append(mar)

def text_width(body):
    sect = body.find(qn('w:sectPr'))
    pg = sect.find(qn('w:pgSz')) if sect is not None else None
    mar = sect.find(qn('w:pgMar')) if sect is not None else None
    if pg is None or mar is None:
        return None
    return int(float(pg.get(qn('w:w')))) - int(float(mar.get(qn('w:left')))) - int(float(mar.get(qn('w:right'))))

def fit_width(tbl, width):
    grid = tbl.find(qn('w:tblGrid'))
    cols = grid.findall(qn('w:gridCol')) if grid is not None else []
    old = [float(c.get(qn('w:w')) or 0) for c in cols]
    total = sum(old)
    if not cols or total <= 0:
        return
    k = width / total
    new = [int(round(w * k)) for w in old]
    new[-1] += width - sum(new)
    for c, w in zip(cols, new):
        c.set(qn('w:w'), str(w))
    for chg in grid.findall(qn('w:tblGridChange')):
        grid.remove(chg)
    tblpr = tbl.find(qn('w:tblPr'))
    for tag in ('w:tblW', 'w:tblInd', 'w:jc'):
        for old_el in tblpr.findall(qn(tag)):
            tblpr.remove(old_el)
    after = None
    for tag in ('w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize'):
        if tblpr.find(qn(tag)) is not None:
            after = tblpr.find(qn(tag))
    els = [parse_xml(f'<w:tblW {NS} w:w="{width}" w:type="dxa"/>'), parse_xml(f'<w:jc {NS} w:val="left"/>'), parse_xml(f'<w:tblInd {NS} w:w="0" w:type="dxa"/>')]
    for el in els:
        after.addnext(el) if after is not None else tblpr.insert(0, el)
        after = el
    for tr in tbl.findall(qn('w:tr')):
        for tc in tr.findall(qn('w:tc')):
            tcpr = tc.find(qn('w:tcPr'))
            tcw = tcpr.find(qn('w:tcW')) if tcpr is not None else None
            if tcw is not None and tcw.get(qn('w:type')) in (None, 'dxa'):
                tcw.set(qn('w:w'), str(int(round(float(tcw.get(qn('w:w')) or 0) * k))))

def _tidy_table(tbl):
    content = is_content_table(tbl)
    for tr in tbl.iter(qn('w:tr')):
        trpr = tr.find(qn('w:trPr'))
        if trpr is not None:
            for h in trpr.findall(qn('w:trHeight')):
                trpr.remove(h)
        for tc in tr.findall(qn('w:tc')):
            _cell_pad(tc)
            paras = tc.findall(qn('w:p'))
            keep = [p for p in paras if not _blank(p)] or paras[:1]
            for p in paras:
                if p not in keep:
                    tc.remove(p)
            for p in keep:
                if content:
                    _align_left(p)
                    _set_spacing(p, before=0, after=0, line=TABLE_LINE, at_least=False)
    if not content:
        paras = [p for p in tbl.iter(qn('w:p'))]
        if len(paras) > 1 and DEMAND_RE.search(dt.clean(_text(paras[0]))):
            _set_spacing(paras[0], after=BOX_HEAD_AFTER)

def tidy_spacing(body):
    els = list(body)
    first = next((i for i, el in enumerate(els) if _is_question(el)), None)
    if first is None:
        return
    for el in els[first:]:
        if el.tag == qn('w:p') and _blank(el):
            body.remove(el)
    width = text_width(body)
    for tbl in [el for el in body if el.tag == qn('w:tbl')]:
        if not any((e is tbl for e in els[first:])):
            continue
        _tidy_table(tbl)
        if width:
            fit_width(tbl, width)
        prev, nxt = (tbl.getprevious(), tbl.getnext())
        if prev is not None and prev.tag == qn('w:p') and (not _is_question(prev)):
            _set_spacing(prev, after=GAP_BEFORE_TABLE if is_content_table(tbl) else GAP_AFTER_TABLE)
        if nxt is not None and nxt.tag == qn('w:p'):
            _set_spacing(nxt, before=GAP_AFTER_TABLE)
        elif nxt is not None and nxt.tag == qn('w:tbl'):
            tbl.addnext(parse_xml(f'<w:p {NS}><w:pPr><w:pStyle w:val="Normal-DK"/><w:spacing w:before="0" w:after="0" w:line="{GAP_BETWEEN_BOXES}" w:lineRule="exact"/></w:pPr></w:p>'))

def section_gaps(body):
    started = False
    for el in body:
        if _is_question(el):
            started = True
            continue
        if not started or el.tag != qn('w:p') or (not _is_heading_para(el)):
            continue
        prev = el.getprevious()
        if prev is None or prev.tag != qn('w:p') or _is_question(prev) or _is_heading_para(prev) or _blank(prev):
            continue
        _set_spacing(el, before=SECTION_GAP)
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
FRAME_COLOUR = '4472C4'
FRAME_W = 9525
BG_TOLERANCE = 18
TRIM_PAD = 0.02

def _picture_part(doc, anchor):
    blip = next(anchor.iter(f'{{{A_NS}}}blip'), None)
    rid = blip.get(R_EMBED) if blip is not None else None
    try:
        return doc.part.related_parts[rid] if rid else None
    except KeyError:
        return None

def _clean_picture(part, trim):
    import io
    from PIL import Image, ImageChops
    img = Image.open(io.BytesIO(part.blob))
    fmt = img.format
    rgb = img.convert('RGB')
    w, h = rgb.size
    edge = [rgb.getpixel((x, 0)) for x in range(0, w, max(1, w // 64))] + [rgb.getpixel((x, h - 1)) for x in range(0, w, max(1, w // 64))] + [rgb.getpixel((0, y)) for y in range(0, h, max(1, h // 64))] + [rgb.getpixel((w - 1, y)) for y in range(0, h, max(1, h // 64))]
    bg = tuple((sorted((c[i] for c in edge))[len(edge) // 2] for i in range(3)))
    if min(bg) < 215:
        return None
    changed = False
    diff = ImageChops.difference(rgb, Image.new('RGB', rgb.size, bg)).convert('L')
    if bg != (255, 255, 255) and max(bg) - min(bg) < 20:
        mask = diff.point(lambda v: 255 if v <= BG_TOLERANCE else 0)
        rgb.paste((255, 255, 255), mask=mask)
        changed = True
    if trim:
        box = diff.point(lambda v: 255 if v > BG_TOLERANCE * 2 else 0).getbbox()
        if box:
            px, py = (int(w * TRIM_PAD), int(h * TRIM_PAD))
            box = (max(0, box[0] - px), max(0, box[1] - py), min(w, box[2] + px), min(h, box[3] + py))
            if box != (0, 0, w, h) and (box[2] - box[0]) * (box[3] - box[1]) < 0.97 * w * h:
                rgb = rgb.crop(box)
                changed = True
    if not changed:
        return None
    buf = io.BytesIO()
    rgb.save(buf, 'PNG' if fmt != 'JPEG' else 'JPEG', quality=95)
    part._blob = buf.getvalue()
    return rgb.size
TEXT_CX = BODY_RIGHT_TAB * 635
WRAP_MAX_CX = int(TEXT_CX * 0.62)
_WRAP_TAGS = ('wrapNone', 'wrapSquare', 'wrapTight', 'wrapThrough', 'wrapTopAndBottom')

def _wrap_el(kind):
    return parse_xml(f'<wp:{kind} xmlns:wp="{WP_NS}"' + (' wrapText="bothSides"' if kind == 'wrapSquare' else '') + '/>')

def is_stamp(anchor):
    dp = anchor.find(f'{{{WP_NS}}}docPr')
    return dp is not None and (dp.get('name') or '').startswith('Super question')

def _final_cx(ext, max_cx, max_cy, scale=1.0):
    cx, cy = (int(ext.get('cx', 0)), int(ext.get('cy', 0)))
    if max_cx and max_cy and cx and cy:
        cx = int(cx * min(scale, max_cx / cx, max_cy / cy))
    return cx

def wrap_diagrams(body, min_cy=1080000, max_cx=None, max_cy=None, scale=1.0):
    n = 0
    for anchor in list(body.iter(f'{{{WP_NS}}}anchor')):
        ext = anchor.find(f'{{{WP_NS}}}extent')
        if ext is None or int(ext.get('cy', 0)) < min_cy:
            continue
        wrap = next((anchor.find(f'{{{WP_NS}}}{t}') for t in _WRAP_TAGS if anchor.find(f'{{{WP_NS}}}{t}') is not None), None)
        if is_stamp(anchor):
            continue
        want = 'wrapSquare' if _final_cx(ext, max_cx, max_cy, scale) <= WRAP_MAX_CX else 'wrapTopAndBottom'
        kind = wrap.tag.split('}')[1] if wrap is not None else None
        if kind in ('wrapSquare', 'wrapTight', 'wrapThrough') and want == 'wrapSquare':
            if anchor.get('behindDoc') == '1':
                anchor.set('behindDoc', '0')
                n += 1
            continue
        if kind == want:
            continue
        new = _wrap_el(want)
        if wrap is not None:
            wrap.addprevious(new)
            wrap.getparent().remove(wrap)
        else:
            ee = anchor.find(f'{{{WP_NS}}}effectExtent')
            (ee if ee is not None else ext).addnext(new)
        anchor.set('behindDoc', '0')
        n += 1
    for inline in list(body.iter(f'{{{WP_NS}}}inline')):
        ext = inline.find(f'{{{WP_NS}}}extent')
        if ext is None or int(ext.get('cy', 0)) < min_cy:
            continue
        p = next((a for a in inline.iterancestors(qn('w:p'))), None)
        if p is None or p.getparent() is not body:
            continue
        if _final_cx(ext, max_cx, max_cy, scale) > WRAP_MAX_CX:
            if not dt.clean(_text(p)):
                _centre(p)
            continue
        cx, cy = (ext.get('cx'), ext.get('cy'))
        ee = inline.find(f'{{{WP_NS}}}effectExtent')
        anchor = parse_xml(f'<wp:anchor xmlns:wp="{WP_NS}" distT="57150" distB="57150" distL="114300" distR="0" simplePos="0" relativeHeight="251660288" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="0"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/></wp:anchor>')
        if ee is not None:
            anchor.append(copy.deepcopy(ee))
        anchor.append(_wrap_el('wrapSquare'))
        for tag in ('docPr', 'cNvGraphicFramePr'):
            el = inline.find(f'{{{WP_NS}}}{tag}')
            if el is not None:
                anchor.append(el)
        graphic = inline.find(f'{{{A_NS}}}graphic')
        if graphic is not None:
            anchor.append(graphic)
        inline.addprevious(anchor)
        inline.getparent().remove(inline)
        if not dt.clean(_text(p)):
            dst = _next_anchor_target(p)
            if dst is not None and _move_float(p, dst) and _blank(p):
                body.remove(p)
        n += 1
    return n

def frame_diagrams(doc, body, *, clean=False, trim=False, max_cx=None, max_cy=None, align_right=False, min_cy=1080000, scale=1.0):
    from docx.oxml import parse_xml
    n = 0
    for anchor in list(body.iter(f'{{{WP_NS}}}anchor')):
        if is_stamp(anchor):
            continue
        ext = anchor.find(f'{{{WP_NS}}}extent')
        if ext is None:
            continue
        cx, cy = (int(ext.get('cx', 0)), int(ext.get('cy', 0)))
        if cy < min_cy or not cx:
            continue
        if clean:
            part = _picture_part(doc, anchor)
            try:
                size = _clean_picture(part, trim) if part is not None else None
            except Exception:
                size = None
            if size:
                cy = int(cx * size[1] / size[0])
                for src in anchor.iter(f'{{{A_NS}}}srcRect'):
                    for k in list(src.attrib):
                        del src.attrib[k]
        k = scale
        if max_cx and max_cy:
            k = min(scale, max_cx / cx, max_cy / cy)
        cx, cy = (int(cx * k), int(cy * k))
        ext.set('cx', str(cx))
        ext.set('cy', str(cy))
        for aext in anchor.iter(f'{{{A_NS}}}ext'):
            if aext.getparent().tag == f'{{{A_NS}}}xfrm':
                aext.set('cx', str(cx))
                aext.set('cy', str(cy))
        ee = anchor.find(f'{{{WP_NS}}}effectExtent')
        if ee is not None:
            for side in ('l', 't', 'r', 'b'):
                ee.set(side, str(FRAME_W * 2))
        if align_right:
            ph = anchor.find(f'{{{WP_NS}}}positionH')
            if ph is not None:
                for c in list(ph):
                    ph.remove(c)
                ph.set('relativeFrom', 'margin')
                al = ph.makeelement(f'{{{WP_NS}}}align', {})
                al.text = 'right'
                ph.append(al)
            pv = anchor.find(f'{{{WP_NS}}}positionV')
            if pv is not None and pv.get('relativeFrom') == 'paragraph':
                for c in list(pv):
                    pv.remove(c)
                off = pv.makeelement(f'{{{WP_NS}}}posOffset', {})
                off.text = '0'
                pv.append(off)
        for sppr in anchor.iter(f'{{{PIC_NS}}}spPr'):
            for old in sppr.findall(f'{{{A_NS}}}ln'):
                sppr.remove(old)
            ln = parse_xml(f'<a:ln xmlns:a="{A_NS}" w="{FRAME_W}"><a:solidFill><a:srgbClr val="{FRAME_COLOUR}"/></a:solidFill></a:ln>')
            after = None
            for tag in ('xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'):
                el = sppr.find(f'{{{A_NS}}}{tag}')
                if el is not None:
                    after = el
            after.addnext(ln) if after is not None else sppr.insert(0, ln)
        n += 1
    return n

def build(input_path, out_path, start_page=None, details=None, notes=None, progress=lambda s, p: None, cancelled=lambda: False):
    details = details or {}
    notes = notes if notes is not None else []
    stem = os.path.splitext(os.path.basename(input_path))[0]
    progress('Reading source', 15)
    doc_in, blocks = dt.slice_blocks(input_path, start_page=start_page, cancelled=cancelled)
    dt.strip_sdt(doc_in)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Restyling answers', 55)
    out = dt.open_template(TEMPLATE)
    body = out.element.body
    proto = [c for c in body if c.tag == qn('w:p')][:5]
    proto = [copy.deepcopy(p) for p in proto]
    dt.clear_body_keep_sections(out)
    tail = body.find(qn('w:sectPr'))

    def is_question(el):
        if el.tag != qn('w:p'):
            return False
        t = dt.clean(_text(el))
        return bool(Q_RE.match(t)) and len(t) > 25
    first_q = next((i for i, el in enumerate(blocks) if is_question(el)), None)
    if first_q is None:
        raise ValueError("No questions found (expected paragraphs like 'Q1. ...' or '395 SRIJAN FLT 1 Q10. ...'). Check the start page.")
    cover_blocks, answer_blocks = (blocks[:first_q], blocks[first_q:])
    if not cover_like(cover_blocks):
        notes.append(cover_cut_note(cover_blocks, start_page))
        cover_blocks = []
    title_paras = []
    for el in cover_blocks:
        if el.tag == qn('w:tbl'):
            break
        if el.tag == qn('w:p') and dt.clean(_text(el)):
            title_paras.append(el)
    test, subject, code = _cover_lines(title_paras, stem, details)
    logo, p_series, p_test, p_subject, p_code = proto
    _retext(p_series, series_line(details))
    _retext(p_test, test)
    _retext(p_subject, subject)
    _retext(p_code, code)
    for p in (logo, p_series, p_test, p_subject, p_code):
        tail.addprevious(p)
    tail.addprevious(_new_para(STYLE_BODY))
    kinds = []
    index_tbl = None
    for el in cover_blocks:
        if el.tag != qn('w:tbl') or empty_box(el):
            continue
        new = dt.copy_block_with_media(out, el, doc_in, before=tail)
        kinds.append(_style_cover_table(new, syllabus_box='syllabus' not in kinds))
        if kinds[-1] == 'index' and index_tbl is None:
            index_tbl = new
        tail.addprevious(_new_para(STYLE_BODY))
    made = []
    if 'syllabus' not in kinds:
        _made_syllabus(out, index_tbl if index_tbl is not None else tail)
        made.append('SYLLABUS box ([syllabus topic])')
    if 'index' not in kinds:
        _made_index(out, tail, _question_list(answer_blocks, is_question))
        made.append('question index (Remark column [remark])')
    if made:
        notes.append('The raw file has no ' + ' / '.join((k for k in ('syllabus', 'index') if k not in kinds)) + " before the first question - the cover's " + ' and '.join(made) + ' were made from the questions; type over the [placeholders].')
    if '[TEST NAME]' in test or '[SUBJECT]' in subject or '[PAPER CODE]' in code:
        notes.append('Cover title lines not in the raw file - type the test name, subject and test code in Test details to fill the [placeholders].')
    if not details.get('series'):
        notes.append(f"Series banner set to '{series_line(details)}' (not in the raw file) - type the series name on the form to change it.")
    end_cover(tail)
    state = {'word_limits': False, 'no_marks': 0}
    questions = red = 0
    for el in answer_blocks:
        if cancelled():
            raise InterruptedError('stopped')
        if el.tag == qn('w:p'):
            brs = el.findall('.//' + qn('w:br'))
            if not dt.clean(_text(el)) and brs and all((b.get(qn('w:type')) == 'page' for b in brs)):
                continue
        new = dt.copy_block_with_media(out, el, doc_in, before=tail)
        if new.tag == qn('w:tbl'):
            red += _drop_red_box(new)
            if new.getparent() is not None:
                _style_box(new, state)
            continue
        if is_question(new):
            red += _drop_red(new)
            if not Q_RE.match(dt.clean(_text(new))):
                new.getparent().remove(new)
                state['retyped_q'] = True
                continue
            _question(new, state)
            questions += 1
            continue
        if state.pop('retyped_q', False):
            if dt.clean(_text(new)):
                red += _drop_red(new)
                _question(new, state)
                questions += 1
                continue
            state['retyped_q'] = True
        extras = _split_at_breaks(new, example_re=EXAMPLE_RE)
        had_text = bool(dt.clean(_text(new)))
        for p in [new] + extras:
            n = _drop_red(p)
            red += n
            if n and _is_empty(p) and (p is not new or had_text):
                p.getparent().remove(p)
        for p in [new] + extras:
            if p.getparent() is None:
                continue
            words = _take_words(p)
            txt = dt.clean(_text(p))
            bulleted = _is_bulleted(p)
            _clear_direct_formatting(p)
            _underline_to_box(p)
            if p is not new or EXAMPLE_RE.match(txt):
                _set_style(p, STYLE_EXAMPLE)
            elif bulleted:
                _set_style(p, STYLE_BULLET)
            else:
                _set_style(p, STYLE_BODY)
            if words:
                prev = p.getprevious()
                while prev is not None and prev.tag == qn('w:p') and _blank(prev):
                    prev = prev.getprevious()
                if not dt.clean(_text(p)) and p.find('.//' + qn('w:drawing')) is None and (prev is not None) and (prev.tag == qn('w:p')) and dt.clean(_text(prev)) and (not _is_question(prev)):
                    p.getparent().remove(p)
                    p = prev
                _put_words(p, words)
    if questions == 0:
        raise ValueError('No questions found. Check the start page.')
    if red:
        notes.append(f'{red} red-highlighted piece(s) of text left out, as the published booklets do (red = cut by the editor).')
    if state['word_limits']:
        notes.append('Word limits added from the marks (10 marks = 150 words, 15 marks = 250 words).')
    if state['no_marks']:
        notes.append(f"{state['no_marks']} question(s) had no marks typed after them (like '10M') - left without a marks label.")
    tidy_spacing(body)
    section_gaps(body)
    if wrap_diagrams(body):
        notes.append("Diagram(s) that had no text beside them (pasted inline or 'in front of text') set to wrap with the text.")
    frame_diagrams(out, body, clean=True, trim=False, align_right=True)
    start_answers(body)
    _keep_together(body, tail)
    progress('Saving', 90)
    out.save(out_path)
    return (out_path, questions)
WP_ANCHOR = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor'
WP_POS_V = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}positionV'
WP_OFFSET = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}posOffset'
WP_EXTENT = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent'
FLOAT_MIN_CY = 1080000
GAP_PT = 30
HEADER_PT = 75
FOOTER_PT = 55
MAX_RENDERS = 20
MAX_STEPS = 8

def _floats(doc):
    out = []
    for p in doc.element.body.iterchildren(qn('w:p')):
        for a in p.iter(WP_ANCHOR):
            if is_stamp(a):
                continue
            ext = a.find(WP_EXTENT)
            if ext is not None and int(ext.get('cy', 0)) >= FLOAT_MIN_CY:
                out.append(p)
                break
    return out

def _is_heading_para(p_el):
    txt = dt.clean(_text(p_el))
    if not txt or len(txt) > 110 or _is_bulleted(p_el) or WORDS_RE.search(txt):
        return False
    ppr = p_el.find(qn('w:pPr'))
    sid = ppr.find(qn('w:pStyle')).get(qn('w:val')) if ppr is not None and ppr.find(qn('w:pStyle')) is not None else ''
    if sid in HEAD_STYLES:
        return True
    if sid in NOT_HEAD_STYLES:
        return False
    for r in p_el.findall(qn('w:r')):
        if not ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip():
            continue
        rpr = r.find(qn('w:rPr'))
        b = rpr.find(qn('w:b')) if rpr is not None else None
        if b is None or b.get(qn('w:val')) in ('0', 'false'):
            return False
    return True

def _next_anchor_target(p_el):
    nxt = p_el.getnext()
    while nxt is not None:
        if nxt.tag != qn('w:p'):
            return None
        if _is_question(nxt):
            return None
        txt = dt.clean(_text(nxt))
        if WORDS_RE.fullmatch(txt or 'x'):
            return None
        if txt and (not _is_heading_para(nxt)) and (next(nxt.iter(WP_ANCHOR), None) is None):
            return nxt
        nxt = nxt.getnext()
    return None

def _move_float(src, dst):
    runs = [r for r in src.findall(qn('w:r')) if next(r.iter(WP_ANCHOR), None) is not None]
    if not runs:
        return False
    first = next((c for c in dst if c.tag != qn('w:pPr')), None)
    for r in runs:
        src.remove(r)
        for a in r.iter(WP_ANCHOR):
            pv = a.find(WP_POS_V)
            off = pv.find(WP_OFFSET) if pv is not None else None
            if off is not None and pv.get('relativeFrom') == 'paragraph':
                off.text = '0'
        if first is not None:
            first.addprevious(r)
        else:
            dst.append(r)
    return True
LIFTED_PENALTY = 1000.0
LIFT_FOOT_PT = 14

def _probe_words(text, n=4):
    words = re.findall('[^\\s:;,.()।]+', text or '')
    return ' '.join(words[:n])

def _float_gaps(pdf_path, n_floats, cover=True, anchor_texts=None):
    import fitz
    pdf = fitz.open(pdf_path)
    placed = []
    for i, page in enumerate(pdf):
        for info in sorted(page.get_image_info(), key=lambda x: x['bbox'][1]):
            x0, y0, x1, y1 = info['bbox']
            if y1 - y0 >= 70 and y0 > HEADER_PT - 10 and (x0 < page.rect.width - 80):
                placed.append((i, y0, y1))

    def body_bottom(page):
        foot = page.rect.height - FOOTER_PT
        bottoms = [b[3] for b in page.get_text('blocks') if HEADER_PT < b[1] < foot]
        bottoms += [im['bbox'][3] for im in page.get_image_info() if HEADER_PT < im['bbox'][1] < foot]
        return max(bottoms) if bottoms else HEADER_PT
    bottoms = [body_bottom(pg) for pg in pdf]
    first = 1 if cover else 0
    full = max(bottoms[first:]) if len(bottoms) > first else pdf[0].rect.height - 72
    gaps = []
    for k in range(n_floats):
        if k >= len(placed):
            gaps.append(0.0)
            continue
        pi, top, bottom = placed[k]
        page = pdf[pi]
        cost = 0.0
        probe = _probe_words(anchor_texts[k]) if anchor_texts and k < len(anchor_texts) else ''
        hits = page.search_for(probe) if probe else []
        if hits and min((h.y0 for h in hits)) > top + 8:
            cost = LIFTED_PENALTY
        elif not hits and bottom >= full - LIFT_FOOT_PT:
            cost = LIFTED_PENALTY
        if not cost and pi > first and (top < page.rect.height * 0.4):
            cost = max(full - bottoms[pi - 1], 0.0)
        gaps.append(cost)
    pdf.close()
    return gaps

def place_diagrams(docx_path, notes=None, cancelled=lambda: False, cover=True):
    from docx import Document
    from .convert import docx_to_pdf
    doc = Document(docx_path)
    moved = 0
    for p in _floats(doc):
        if _is_heading_para(p):
            dst = _next_anchor_target(p)
            if dst is not None and _move_float(p, dst):
                moved += 1
    doc.save(docx_path)
    probe = os.path.splitext(docx_path)[0] + '._layout.pdf'
    renders = 0

    def render():
        nonlocal renders
        if cancelled():
            raise InterruptedError('stopped')
        docx_to_pdf(docx_path, probe)
        renders += 1
        floats = _floats(Document(docx_path))
        return _float_gaps(probe, len(floats), cover=cover, anchor_texts=[_text(f) for f in floats])
    try:
        gaps = render()
        k = 0
        while k < len(gaps) and renders < MAX_RENDERS:
            if gaps[k] <= GAP_PT:
                k += 1
                continue
            with open(docx_path, 'rb') as fh:
                best = (gaps[k], fh.read(), gaps, 0)
            steps = 0
            while renders < MAX_RENDERS and steps < MAX_STEPS:
                doc = Document(docx_path)
                floats = _floats(doc)
                dst = _next_anchor_target(floats[k])
                if dst is None or not _move_float(floats[k], dst):
                    break
                doc.save(docx_path)
                steps += 1
                trial = render()
                if trial[k] < best[0]:
                    with open(docx_path, 'rb') as fh:
                        best = (trial[k], fh.read(), trial, steps)
                if trial[k] <= GAP_PT:
                    break
            with open(docx_path, 'wb') as fh:
                fh.write(best[1])
            gaps = best[2]
            moved += best[3]
            k += 1
    except InterruptedError:
        raise
    except Exception as e:
        if notes is not None:
            notes.append(f'Diagram placement could not be checked ({type(e).__name__}); diagrams stay where the raw file put them.')
    finally:
        if os.path.exists(probe):
            os.remove(probe)
    if moved and notes is not None:
        notes.append(f'Diagram anchors moved {moved} paragraph(s) down so no page is left with a gap above a diagram.')
    return moved

def check_question_pages(docx_path, pdf_path, notes):
    import fitz
    from docx import Document

    def probe(text):
        words = re.findall("[A-Za-z0-9']+", text)
        return ' '.join(words[:6])
    body = Document(docx_path).element.body
    pdf = fitz.open(pdf_path)
    try:
        for n, q in enumerate([el for el in body if _is_question(el)], start=1):
            first = _answer_start(q)
            if first is None:
                continue
            q_key, a_key = (probe(_text(q)), probe(_text(first)))
            if not q_key or not a_key:
                continue
            q_page = next((i for i in range(1, len(pdf)) if pdf[i].search_for(q_key)), None)
            if q_page is None:
                continue
            a_page = next((i for i in range(q_page, len(pdf)) if pdf[i].search_for(a_key)), None)
            if a_page is not None and a_page != q_page:
                notes.append(f'Check page {q_page + 1}: question {n} ends the page without the start of its answer.')
    finally:
        pdf.close()

def process(input_path, workdir, variant='English', start_page=None, progress=lambda s, p: None, cancelled=lambda: False, details=None, **kw):
    os.makedirs(workdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(workdir, f'{stem}_Ans Booklet_{variant}.docx')
    notes = []
    _, n = build(input_path, out_path, start_page=start_page, details=details, notes=notes, progress=progress, cancelled=cancelled)
    progress('Placing diagrams', 92)
    place_diagrams(out_path, notes, cancelled=cancelled)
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
        mains_check.run(input_path, out_path, pdf, notes, lang='en', cover=True)
    progress('Done', 100)
    notes.insert(0, f'{n} question(s) formatted.')
    return (out_path, notes)
