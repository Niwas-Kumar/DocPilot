import copy
import math
import os
import re
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from . import docx_tools as dt
TEMPLATE = 'prelims_qb_bilingual.docx'
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
Q_RE = re.compile('^\\s*(\\d{1,3})\\s*[.)]\\s*(?=\\S)')
BARE_NUM_RE = re.compile('^\\s*(\\d{1,3})\\s*[.)]\\s*$')
OPTION_RE = re.compile('^\\s*\\(?\\s*([A-Da-d])\\s*\\)')
KEY_RE = re.compile('^\\s*(\\d{1,3})[.)]\\s*\\(?\\s*[A-Da-d]\\s*\\)?\\s*$')
SOL_RE = re.compile('^\\s*\\d{1,3}[.)]\\s*(Text\\s*Solution|Solution)\\s*:?\\s*$', re.I)
MAX_PER_PAGE = 12
STEM_IND = (432, 432)
OPT_IND = (851, 851)
STATEMENT_IND = (851, 419)
STATEMENT_STEP = 425
QUESTION_GAP = '170'
TIGHT_SPACING = {'hi': ('0', '0', '140'), 'en': ('10', '10', '110')}
ENGLISH_FONT = 'Times New Roman'
TAB_STOPS = (426, 851, 1276)
SPACING = dict(before='30', after='30', line='271', lineRule='auto')
BODY_FONT = 'Nirmala UI'
BODY_SZ = '20'
HINDI_FONT = BODY_FONT
HINDI_SZ = BODY_SZ

def _text(el):
    out = []
    for node in el.iter():
        if node.tag == qn('w:t'):
            out.append(node.text or '')
        elif node.tag == qn('w:tab'):
            out.append('\t')
    return ''.join(out)

def split_questions(blocks):
    questions = []
    current = None
    for el in blocks:
        if el.tag != qn('w:p'):
            if current is not None:
                current['blocks'].append(el)
            continue
        txt = dt.clean(_text(el))
        if not txt:
            if current is not None:
                current['blocks'].append(el)
            continue
        if SOL_RE.match(txt) or (KEY_RE.match(txt) and len(questions) > 1):
            break
        bare = BARE_NUM_RE.match(txt)
        m = bare or Q_RE.match(txt)
        if m and (not OPTION_RE.match(txt)) and (not KEY_RE.match(txt)):
            n = int(m.group(1))
            if not questions or n > questions[-1]['no']:
                current = {'no': n, 'blocks': [el]}
                questions.append(current)
                continue
        if current is not None:
            current['blocks'].append(el)
    return questions

def _title_line(doc, text, before, size_half=None):
    from xml.sax.saxutils import escape
    sz = f'<w:sz w:val="{size_half}"/><w:szCs w:val="{size_half}"/>' if size_half else ''
    p = parse_xml(f'<w:p {NS}><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/>{sz}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>')
    before.addprevious(p)
    return p

def _strip_trailing_breaks(p_el):
    content = (qn('w:t'), qn('w:br'), qn('w:tab'), qn('w:drawing'), qn('w:pict'), qn('w:object'), qn('w:sym'), qn('w:cr'))
    for node in reversed(list(p_el.iter(*content))):
        if node.tag == qn('w:t') and (not (node.text or '').strip()):
            continue
        if node.tag in (qn('w:br'), qn('w:cr')) and node.get(qn('w:type')) in (None, 'textWrapping'):
            node.getparent().remove(node)
            continue
        break
    for r in list(p_el.iter(qn('w:r'))):
        if all((c.tag == qn('w:rPr') for c in r)) and r.getparent() is not None:
            r.getparent().remove(r)

def _leading(spec):
    s = str(spec)
    return (s[:-1], True) if s.endswith('t') else (s, False)

def _normalize_qb(p_el, lang, line='271', statement=None, question_gap=False):
    if statement is not None:
        _type_statement_label(p_el, statement[0])
    txt = dt.clean(_text(p_el))
    is_option = bool(OPTION_RE.match(txt))
    is_stem = bool(Q_RE.match(txt)) and (not is_option)
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    num_pr = ppr.find(qn('w:numPr'))
    if num_pr is not None:
        ppr.remove(num_pr)
    if statement is not None:
        num_pr = None
    mark_rpr = ppr.find(qn('w:rPr'))
    if mark_rpr is not None:
        ppr.remove(mark_rpr)
    for child in list(ppr):
        ppr.remove(child)
    has_num = num_pr is not None
    if num_pr is not None:
        ppr.append(num_pr)
    tabs = ppr.makeelement(qn('w:tabs'), {})
    for pos in TAB_STOPS:
        t = tabs.makeelement(qn('w:tab'), {})
        t.set(qn('w:val'), 'left')
        t.set(qn('w:pos'), str(pos))
        tabs.append(t)
    ppr.append(tabs)
    sp = ppr.makeelement(qn('w:spacing'), {})
    vals = dict(SPACING)
    vals['line'], tight = _leading(line)
    if tight:
        vals['before'], vals['after'] = TIGHT_SPACING[lang][:2]
    if question_gap:
        vals['before'] = TIGHT_SPACING[lang][2] if tight else QUESTION_GAP
    for k, v in vals.items():
        sp.set(qn(f'w:{k}'), v)
    ppr.append(sp)
    if statement is not None:
        level = statement[1]
        ind = ppr.makeelement(qn('w:ind'), {})
        ind.set(qn('w:left'), str(STATEMENT_IND[0] + STATEMENT_STEP * level))
        ind.set(qn('w:hanging'), str(STATEMENT_IND[1]))
        ppr.append(ind)
    elif not has_num:
        left, hang = OPT_IND if is_option else STEM_IND if is_stem else (STEM_IND[0], 0)
        ind = ppr.makeelement(qn('w:ind'), {})
        ind.set(qn('w:left'), str(left))
        if hang:
            ind.set(qn('w:hanging'), str(hang))
        ppr.append(ind)
    jc = ppr.makeelement(qn('w:jc'), {})
    jc.set(qn('w:val'), 'both')
    ppr.append(jc)
    if mark_rpr is not None:
        ppr.append(mark_rpr)
    if lang == 'hi':
        _force_hindi_font(p_el)
    else:
        _force_english_font(p_el)
    _no_bold(p_el)
SYMBOL_FONTS = {'symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings', 'cambria math', 'mt extra'}

def _force_english_font(p_el):
    for r in p_el.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            continue
        rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            continue
        current = (rf.get(qn('w:ascii')) or rf.get(qn('w:hAnsi')) or '').lower()
        if current in SYMBOL_FONTS:
            continue
        for attr in list(rf.attrib):
            if attr.endswith('Theme'):
                del rf.attrib[attr]
        for slot in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
            rf.set(qn(slot), ENGLISH_FONT)

def _type_statement_label(p_el, label):
    runs = [r for r in p_el.iter(qn('w:r')) if ''.join((t.text or '' for t in r.findall(qn('w:t')))).strip()]
    rpr = copy.deepcopy(runs[0].find(qn('w:rPr'))) if runs and runs[0].find(qn('w:rPr')) is not None else None
    if rpr is not None:
        for tag in ('w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:u'):
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)
    ppr = p_el.find(qn('w:pPr'))
    anchor = ppr if ppr is not None else None
    for piece in ('label', 'tab'):
        r = p_el.makeelement(qn('w:r'), {})
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        if piece == 'label':
            t = r.makeelement(qn('w:t'), {})
            t.set(qn('xml:space'), 'preserve')
            t.text = label
            r.append(t)
        else:
            r.append(r.makeelement(qn('w:tab'), {}))
        if anchor is not None:
            anchor.addnext(r)
        else:
            p_el.insert(0, r)
        anchor = r

def _list_labels(src_doc):
    cached = getattr(src_doc, '_dp_list_labels', None)
    if cached is not None:
        return cached
    labels = {}
    try:
        numbering = src_doc.part.numbering_part.element
    except Exception:
        src_doc._dp_list_labels = labels
        return labels
    abstract = {a.get(qn('w:abstractNumId')): a for a in numbering.findall(qn('w:abstractNum'))}
    nums = {}
    for n in numbering.findall(qn('w:num')):
        ref = n.find(qn('w:abstractNumId'))
        overrides = {}
        for ov in n.findall(qn('w:lvlOverride')):
            so = ov.find(qn('w:startOverride'))
            if so is not None:
                overrides[int(ov.get(qn('w:ilvl')))] = int(so.get(qn('w:val')))
        nums[n.get(qn('w:numId'))] = (ref.get(qn('w:val')) if ref is not None else None, overrides)

    def level_def(aid, ilvl):
        a = abstract.get(aid)
        if a is None:
            return None
        return next((l for l in a.findall(qn('w:lvl')) if l.get(qn('w:ilvl')) == str(ilvl)), None)

    def fmt(value, kind):
        if kind in ('decimal',):
            return str(value)
        if kind == 'decimalZero':
            return f'{value:02d}'
        if kind in ('lowerLetter', 'upperLetter'):
            s = chr(ord('a') + (value - 1) % 26) * ((value - 1) // 26 + 1)
            return s if kind == 'lowerLetter' else s.upper()
        if kind in ('lowerRoman', 'upperRoman'):
            out, n = ('', value)
            for v, r in ((1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'), (100, 'c'), (90, 'xc'), (50, 'l'), (40, 'xl'), (10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')):
                while n >= v:
                    out, n = (out + r, n - v)
            return out if kind == 'lowerRoman' else out.upper()
        return None
    counters = {}
    seen_num = set()
    for p in src_doc.element.body.iter(qn('w:p')):
        ppr = p.find(qn('w:pPr'))
        npr = ppr.find(qn('w:numPr')) if ppr is not None else None
        if npr is None:
            continue
        nid_el, il_el = (npr.find(qn('w:numId')), npr.find(qn('w:ilvl')))
        nid = nid_el.get(qn('w:val')) if nid_el is not None else None
        if nid in (None, '0') or nid not in nums:
            continue
        ilvl = int(il_el.get(qn('w:val'))) if il_el is not None else 0
        aid, overrides = nums[nid]
        lvl = level_def(aid, ilvl)
        if lvl is None:
            continue
        state = counters.setdefault(aid, {})
        if nid not in seen_num:
            seen_num.add(nid)
            for lv, start in overrides.items():
                state[lv] = start - 1
        start_el = lvl.find(qn('w:start'))
        start = int(start_el.get(qn('w:val'))) if start_el is not None else 0
        state[ilvl] = state.get(ilvl, start - 1) + 1
        for deeper in [k for k in state if k > ilvl]:
            del state[deeper]
        kind_el = lvl.find(qn('w:numFmt'))
        kind = kind_el.get(qn('w:val')) if kind_el is not None else 'decimal'
        text_el = lvl.find(qn('w:lvlText'))
        text = text_el.get(qn('w:val')) if text_el is not None else ''
        if kind == 'bullet' or not text:
            continue
        label, ok = (text, True)
        for k in range(ilvl + 1):
            if f'%{k + 1}' not in label:
                continue
            k_def = level_def(aid, k)
            k_kind = k_def.find(qn('w:numFmt')).get(qn('w:val')) if k_def is not None and k_def.find(qn('w:numFmt')) is not None else 'decimal'
            k_start = int(k_def.find(qn('w:start')).get(qn('w:val'))) if k_def is not None and k_def.find(qn('w:start')) is not None else 0
            rendered = fmt(state.get(k, k_start), k_kind)
            if rendered is None:
                ok = False
                break
            label = label.replace(f'%{k + 1}', rendered)
        if ok:
            labels[p] = (label, ilvl)
    src_doc._dp_list_labels = labels
    return labels

def _no_bold(el):
    after = (qn('w:rStyle'), qn('w:rFonts'))
    for r in el.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            rpr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rpr)
        _bold_off(rpr, after)
    for ppr in el.iter(qn('w:pPr')):
        mark = ppr.find(qn('w:rPr'))
        if mark is not None:
            _bold_off(mark, (qn('w:ins'), qn('w:del'), qn('w:moveFrom'), qn('w:moveTo'), qn('w:rStyle'), qn('w:rFonts')))

def _bold_off(rpr, after):
    for tag in ('w:b', 'w:bCs'):
        for old in rpr.findall(qn(tag)):
            rpr.remove(old)
    pos = sum((1 for c in rpr if c.tag in after))
    for tag in ('w:bCs', 'w:b'):
        off = rpr.makeelement(qn(tag), {})
        off.set(qn('w:val'), '0')
        rpr.insert(pos, off)

def _force_rpr(rpr):
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = rpr.makeelement(qn('w:rFonts'), {})
        rpr.insert(0, rf)
    for slot in ('w:ascii', 'w:hAnsi', 'w:cs'):
        rf.set(qn(slot), BODY_FONT)
    for tag in ('w:sz', 'w:szCs'):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set(qn('w:val'), BODY_SZ)

def _force_hindi_font(p_el):
    for r in p_el.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            rpr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rpr)
        _force_rpr(rpr)
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    mark = ppr.find(qn('w:rPr'))
    if mark is None:
        mark = ppr.makeelement(qn('w:rPr'), {})
        ppr.append(mark)
    _force_rpr(mark)
COLUMN_W = (12240 - 1134 - 1041 - 720) // 2

def _fit_table_to_column(tbl_el, lang):
    from docx.oxml import parse_xml
    tblpr = tbl_el.find(qn('w:tblPr'))
    if tblpr is None:
        tblpr = tbl_el.makeelement(qn('w:tblPr'), {})
        tbl_el.insert(0, tblpr)
    for tag in ('w:tblpPr', 'w:tblOverlap', 'w:tblW', 'w:tblLayout', 'w:tblInd'):
        for old in tblpr.findall(qn(tag)):
            tblpr.remove(old)
    rows = tbl_el.findall(qn('w:tr'))
    grid = tbl_el.find(qn('w:tblGrid'))
    widths = [int(g.get(qn('w:w')) or 0) for g in grid.findall(qn('w:gridCol'))] if grid is not None else []
    if not widths or not all(widths):
        n = max((sum((int(tc.find(qn('w:tcPr')).find(qn('w:gridSpan')).get(qn('w:val')) if tc.find(qn('w:tcPr')) is not None and tc.find(qn('w:tcPr')).find(qn('w:gridSpan')) is not None else 1) for tc in r.findall(qn('w:tc')))) for r in rows), default=1)
        widths = [1] * n
    total = sum(widths)
    scaled = [COLUMN_W * w // total for w in widths]
    scaled[-1] += COLUMN_W - sum(scaled)
    if grid is not None:
        tbl_el.remove(grid)
    grid = parse_xml(f'<w:tblGrid {NS}>' + ''.join((f'<w:gridCol w:w="{w}"/>' for w in scaled)) + '</w:tblGrid>')
    tblpr.addnext(grid)
    tblpr.append(parse_xml(f'<w:tblW {NS} w:w="{COLUMN_W}" w:type="dxa"/>'))
    tblpr.append(parse_xml(f'<w:tblInd {NS} w:w="0" w:type="dxa"/>'))
    tblpr.append(parse_xml(f'<w:tblLayout {NS} w:type="autofit"/>'))
    rank = {qn(f'w:{t}'): i for i, t in enumerate(('tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange'))}
    for child in sorted(tblpr, key=lambda c: rank.get(c.tag, len(rank))):
        tblpr.remove(child)
        tblpr.append(child)
    for tr in rows:
        for tc in tr.findall(qn('w:tc')):
            tcpr = tc.find(qn('w:tcPr'))
            if tcpr is None:
                tcpr = tc.makeelement(qn('w:tcPr'), {})
                tc.insert(0, tcpr)
            for old in tcpr.findall(qn('w:tcW')):
                tcpr.remove(old)
            tcpr.insert(0, parse_xml(f'<w:tcW {NS} w:w="0" w:type="auto"/>'))
    for p in tbl_el.iter(qn('w:p')):
        ppr = p.find(qn('w:pPr'))
        if ppr is None:
            ppr = p.makeelement(qn('w:pPr'), {})
            p.insert(0, ppr)
        jc = ppr.find(qn('w:jc'))
        if jc is None:
            jc = ppr.makeelement(qn('w:jc'), {})
            jc.set(qn('w:val'), 'left')
            later = [c for c in ppr if c.tag in {qn(f'w:{t}') for t in ('textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange')}]
            if later:
                later[0].addprevious(jc)
            else:
                ppr.append(jc)
        elif jc.get(qn('w:val')) in ('both', 'distribute'):
            jc.set(qn('w:val'), 'left')
        if lang == 'hi':
            _force_hindi_font(p)
        else:
            _force_english_font(p)

def _is_blank_paragraph(el):
    if el.tag != qn('w:p') or dt.clean(_text(el)):
        return False
    return not any(el.iter(qn('w:drawing'), qn('w:pict'), qn('w:object')))

def _join_bare_number(num_p, text_p):
    _strip_trailing_breaks(num_p)
    if num_p.find('.//' + qn('w:tab')) is None:
        num_p.append(parse_xml(f'<w:r {NS}><w:tab/></w:r>'))
    for child in list(text_p):
        if child.tag != qn('w:pPr'):
            num_p.append(child)
    text_p.getparent().remove(text_p)

def _column_break_paragraph():
    return parse_xml(f'<w:p {NS}><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:br w:type="column"/></w:r></w:p>')

def _emit_group_blocks(out, table, src_doc, group, lang, tail, break_before, line='271', split=None):
    lines = (line,) if isinstance(line, str) else tuple(line)
    first = True
    para_count = 0
    first_para_of = {}
    labels = _list_labels(src_doc)
    for qi, n in enumerate(group):
        right = bool(split) and qi >= split
        ln = lines[min(int(right), len(lines) - 1)]
        opens_column = qi == 0 or (bool(split) and qi == split)
        if split and qi == split:
            tail.addprevious(_column_break_paragraph())
            para_count += 1
        first_para_of[n] = None
        blocks = list(table[n]['blocks'])
        while len(blocks) > 1 and _is_blank_paragraph(blocks[-1]):
            blocks.pop()
        merge = len(blocks) > 1 and blocks[0].tag == qn('w:p') and (blocks[1].tag == qn('w:p')) and BARE_NUM_RE.match(dt.clean(_text(blocks[0]))) and dt.clean(_text(blocks[1]))
        for bi, el in enumerate(blocks):
            if merge and bi == 1:
                continue
            new = dt.copy_block_with_media(out, el, src_doc, before=tail)
            if merge and bi == 0:
                _join_bare_number(new, dt.copy_block_with_media(out, blocks[1], src_doc, before=tail))
            if new.tag == qn('w:p'):
                _strip_trailing_breaks(new)
                _lower_option_labels(new)
                _normalize_qb(new, lang, line=ln, statement=labels.get(el), question_gap=first_para_of[n] is None and (not opens_column))
                if first and break_before:
                    ppr = new.find(qn('w:pPr'))
                    pb = ppr.makeelement(qn('w:pageBreakBefore'), {})
                    ppr.insert(0 if ppr.find(qn('w:pStyle')) is None else 1, pb)
                if first_para_of[n] is None:
                    first_para_of[n] = para_count
                para_count += 1
                first = False
            else:
                if new.tag == qn('w:tbl'):
                    _fit_table_to_column(new, lang)
                    _no_bold(new)
                para_count += dt.word_paragraph_count(new)
                first = False
    return (first_para_of, para_count)

def _lower_option_labels(p_el):
    for t in p_el.iter(qn('w:t')):
        if not t.text:
            continue
        t.text = re.sub('\\(\\s*([A-D])\\s*\\)', lambda m: '(' + m.group(1).lower() + ')', t.text)

def _page_break(before):
    before.addprevious(parse_xml(f'<w:p {NS}><w:r><w:br w:type="page"/></w:r></w:p>'))

def _section_break_continuous(before, cols=2):
    before.addprevious(parse_xml(f'<w:p {NS}><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/><w:pgMar w:top="1340" w:right="1041" w:bottom="1276" w:left="1134" w:header="720" w:footer="432"/><w:cols w:num="{cols}" w:space="720" w:sep="1"/></w:sectPr></w:pPr></w:p>'))

def _write_probe(table, src_doc, lang, numbers, probe_path, groups=None, layout=None, langs=('hi', 'en')):
    out = _open_booklet(langs)
    tail = _find_sentinel(out)
    if tail is not None:
        offset = _paragraph_offset(out, tail)
    else:
        anchors = dt.clear_body_keep_sections(out)
        place = anchors[0] if anchors else out.element.body.find(qn('w:sectPr'))
        tail = out.element.body.find(qn('w:sectPr'))
        _title_line(out, '[TEST SERIES]', place, size_half=40)
        _title_line(out, '[TEST NAME]', place, size_half=36)
        offset = 3
    order = groups if groups else [list(numbers)]
    first_para_of = {}
    group_last = {}
    para_count = 0
    for gi, group in enumerate(order):
        split, line = (layout or {}).get(gi, (None, '271'))
        fmap, cnt = _emit_group_blocks(out, table, src_doc, group, lang, tail, break_before=gi > 0 or (lang == 'en' and len(langs) > 1), line=line, split=split)
        for n, i in fmap.items():
            first_para_of[n] = i + para_count if i is not None else None
        para_count += cnt
        group_last[gi] = para_count - 1
    if tail.tag == qn('w:p'):
        _break_before_back_matter(tail)
        tail.getparent().remove(tail)
    out.save(probe_path)
    return ({n: i + offset if i is not None else None for n, i in first_para_of.items()}, {gi: i + offset for gi, i in group_last.items()})
BODY_Y = (60.0, 737.3)
MID_X = 306.0
TARGET_BOTTOM = 731.0
FILL_TOL = 5.0
L_MIN, L_FIT, L_CAP = (240, 245, 384)
NAT = 13.0
FLOW_LOSS = 14.0
MAX_Q = 6
EMPTY_COLUMN = 1000.0
TIGHT_COST = 20000.0
FLOW_COST = 200000.0

def _join(lang, tight):
    if tight:
        return (int(TIGHT_SPACING[lang][1]) + int(TIGHT_SPACING[lang][2])) / 20.0
    return (int(SPACING['after']) + int(QUESTION_GAP)) / 20.0

def _column_extents(page):
    boxes = []
    for b in page.get_text('dict')['blocks']:
        if b['type'] == 0:
            for ln in b['lines']:
                if ''.join((s['text'] for s in ln['spans'])).strip():
                    boxes.append(tuple(ln['bbox']))
        else:
            boxes.append(tuple(b['bbox']))
    for d in page.get_drawings():
        r = d['rect']
        if r.width > 2:
            boxes.append((r.x0, r.y0, r.x1, r.y1))
    boxes = [b for b in boxes if b[1] > BODY_Y[0] and b[3] < BODY_Y[1]]
    left = [b for b in boxes if b[2] < MID_X]
    right = [b for b in boxes if b[0] > MID_X]
    return {'top': min((b[1] for b in left)) if left else None, 'lb': max((b[3] for b in left)) if left else None, 'rtop': min((b[1] for b in right)) if right else None, 'rb': max((b[3] for b in right)) if right else None}

def _render(table, src_doc, lang, numbers, workdir, groups, layout, cancelled, langs=('hi', 'en')):
    import time
    import fitz
    probe = os.path.join(workdir, f'_probe_{lang}.docx')
    pdf = os.path.join(workdir, f'_probe_{lang}.pdf')
    idx, last_idx = _write_probe(table, src_doc, lang, numbers, probe, groups, layout, langs)
    wanted = [i for i in idx.values() if i is not None] + list(last_idx.values())
    for attempt in range(3):
        try:
            got, _total = dt.pages_of_paragraphs(probe, wanted, cancelled, pdf_path=pdf)
            break
        except InterruptedError:
            raise
        except Exception:
            if attempt == 2:
                raise
            from .convert import _kill_orphan_word
            _kill_orphan_word()
            time.sleep(3 * (attempt + 1))
            fresh = os.path.join(workdir, f'_probe_{lang}_{attempt + 1}.docx')
            os.replace(probe, fresh)
            probe = fresh
    doc = fitz.open(pdf)
    cache = {}

    def extents(pno):
        if pno not in cache:
            cache[pno] = _column_extents(doc[pno - 1]) if pno and 1 <= pno <= len(doc) else None
        return cache[pno]
    res = []
    for gi, group in enumerate(groups):
        split = layout[gi][0]
        first = got.get(idx.get(group[0]))
        last = got.get(last_idx[gi])
        rpage = got.get(idx.get(group[split])) if split else None
        res.append({'first': first, 'last': last, 'right_page': rpage, 'page': extents(first), 'next': extents(first + 1) if first and last != first else None})
    doc.close()
    for f in (probe, pdf):
        try:
            os.remove(f)
        except OSError:
            pass
    return res
LANG_LABEL = {'en': 'English', 'hi': 'Hindi'}

def _oversize_message(oversized, single=False):
    if not oversized:
        return 'Page-fit measurement could not settle. No single question is oversized, so this is a bug - please send the two files.'
    bits = []
    for n in sorted(oversized):
        langs = ' and '.join((LANG_LABEL.get(l, l) for l in sorted(oversized[n])))
        bits.append(f'Q{n} ({langs})')
    which = '; '.join(bits)
    why = 'cannot be printed whole' if single else 'cannot keep Hindi and English on matching pages'
    return f"These questions are taller than one page, so the booklet {why}: {which}. Usually one of two things: the question really does carry a very large table or image (shrink it in the source file), or the question numbering slips there - a missing, repeated or out-of-order number makes one question swallow the ones after it, so check the numbering around {which.split(' ')[0]} in {('the file' if single else 'both files')}."

def _flow_height(e):
    if not e or e['top'] is None:
        return 0.0
    h = e['lb'] - e['top']
    if e['rb'] is not None:
        h += e['rb'] - e['rtop']
    return h

def _lstar(m, i, j, cap, tight=False):
    k = j - i
    a = sum(m['at' if tight else 'a'][i:j]) + (k - 1) * (m['joint' if tight else 'join'] - NAT)
    b = sum(m['b'][i:j]) + (k - 1) * NAT
    return 240.0 * (cap - a) / b if b > 0 else math.inf

def _slope(m, i, j):
    return (sum(m['b'][i:j]) + (j - i - 1) * NAT) / 240.0

def _fill_column(m, i, j, cap):
    L = _lstar(m, i, j, cap)
    if L >= L_FIT:
        return (L, False)
    L = _lstar(m, i, j, cap, tight=True)
    return (L, True) if L >= L_FIT else (None, None)

def _plan_page(model, i, j):

    def cost(L, tight):
        return L * L + (TIGHT_COST if tight else 0.0)
    total, choice = (0.0, {})
    for lang, m in model.items():
        cap = m['cap_first'] if i == 0 else m['cap']
        L, t = _fill_column(m, i, j, 2 * cap - FLOW_LOSS)
        flow = None if L is None else (2 * cost(L, t) + (0.0 if any(m['tall'][i:j]) else FLOW_COST), (None, [L], [_slope(m, i, j)], [t]))
        if any(m['tall'][i:j]):
            if flow is None:
                return None
            total += flow[0]
            choice[lang] = flow[1]
            continue
        best = None
        for s in range(i + 1, j + 1):
            Ll, tl = _fill_column(m, i, s, cap)
            if s < j:
                Lr, tr = _fill_column(m, s, j, cap)
            else:
                Lr, tr = (EMPTY_COLUMN, False)
            if Ll is None or Lr is None:
                continue
            c = cost(Ll, tl) + cost(Lr, tr)
            if best is None or c < best[0]:
                if s < j:
                    best = (c, (s - i, [Ll, Lr], [_slope(m, i, s), _slope(m, s, j)], [tl, tr]))
                else:
                    best = (c, (None, [Ll], [_slope(m, i, s)], [tl]))
        if best is None:
            best = flow
        if best is None:
            return None
        total += best[0]
        choice[lang] = best[1]
    return (total, choice)

def _plan_pages(model, n, banned):
    INF = (math.inf, math.inf)
    best = [INF] * (n + 1)
    best[0] = (0, 0.0)
    back = [None] * (n + 1)
    for j in range(1, n + 1):
        for i in range(max(0, j - MAX_Q), j):
            if best[i] == INF or (i, j) in banned:
                continue
            plan = _plan_page(model, i, j)
            if plan is None:
                continue
            cand = (best[i][0] + 1, best[i][1] + plan[0])
            if cand < best[j]:
                best[j], back[j] = (cand, (i, plan[1]))
    if best[n] == INF:
        return None
    pages, j = ([], n)
    while j:
        i, choice = back[j]
        pages.append((i, j, choice))
        j = i
    return pages[::-1]

def measure_groups(en_by, hi_by, en_doc, hi_doc, numbers, workdir, cancelled, progress=None):
    os.makedirs(workdir, exist_ok=True)
    sources = tuple((s for s in (('en', en_by, en_doc), ('hi', hi_by, hi_doc)) if s[1] is not None))
    langs = tuple((l for l, _t, _d in sources))
    booklet = ('hi', 'en') if len(langs) > 1 else langs
    single = len(langs) == 1
    n = len(numbers)
    oversized = {}

    def tick(msg, pct):
        if cancelled():
            raise InterruptedError('stopped')
        if progress:
            progress(msg, pct)
    singles = [[q] for q in numbers]
    model = {}
    for lang, table, src in sources:
        hs = {}
        for spec in (str(L_MIN), '330', f'{L_MIN}t'):
            tick(f'Measuring {LANG_LABEL[lang]} questions', 60)
            lay = {gi: (None, spec) for gi in range(n)}
            hs[spec] = _render(table, src, lang, numbers, workdir, singles, lay, cancelled, booklet)
        base = hs[str(L_MIN)]
        for q, r in zip(numbers, base):
            if not r['first'] or r['last'] != r['first']:
                oversized.setdefault(q, set()).add(lang)
        if oversized:
            continue
        tops = [r['page']['top'] for r in base if r['page']['top']]
        top_normal = sorted(tops)[len(tops) // 2]
        top_first = base[0]['page']['top'] or top_normal
        cap = TARGET_BOTTOM - top_normal

        def height(r, ref):
            return _flow_height(r['page']) + (r['page']['top'] or 0) - (ref['page']['top'] or 0)
        a, at, b, tall = ([], [], [], [])
        for r1, r2, rt in zip(base, hs['330'], hs[f'{L_MIN}t']):
            h1 = _flow_height(r1['page'])
            if r2['first'] and r2['last'] == r2['first']:
                h2 = height(r2, r1)
            else:
                h2 = h1 * 330 / L_MIN
            slope = max((h2 - h1) / ((330 - L_MIN) / 240.0), 1.0)
            b.append(slope)
            a.append(h1 - slope * L_MIN / 240.0)
            ht = height(rt, r1) if rt['first'] and rt['last'] == rt['first'] else h1
            ht = min(ht, h1)
            at.append(ht - slope * L_MIN / 240.0)
            tall.append(ht > cap)
        model[lang] = {'a': a, 'at': at, 'b': b, 'tall': tall, 'join': _join(lang, False), 'joint': _join(lang, True), 'cap': cap, 'cap_first': TARGET_BOTTOM - top_first}
    if oversized:
        raise RuntimeError(_oversize_message(oversized, single))
    banned = set()

    def start(pages):
        st = []
        for i, j, choice in pages:
            for lang in langs:
                split, Ls, slopes, tights = choice[lang]
                st.append({'i': i, 'j': j, 'lang': lang, 'split': split, 'slopes': slopes, 'tight': tights, 'try': [max(L_MIN, min(L_CAP, int(L) - 4)) for L in Ls], 'lo': [None] * len(Ls), 'hi': [L_CAP + 1] * len(Ls)})
        return st

    def specs(s, key):
        return [f"{L}{('t' if t else '')}" for L, t in zip(s[key], s['tight'])]
    pages = _plan_pages(model, n, banned)
    if pages is None:
        raise RuntimeError(_oversize_message(oversized, single))
    state = start(pages)
    for rnd in range(10):
        tick(f'Fitting columns (round {rnd + 1}, {len(pages)} page pairs)', min(62 + 2 * rnd, 72))
        groups = [numbers[i:j] for i, j, _c in pages]
        results = {}
        for lang, table, src in sources:
            mine = [s for s in state if s['lang'] == lang]
            lay = {gi: (s['split'], specs(s, 'try')) for gi, s in enumerate(mine)}
            for s, r in zip(mine, _render(table, src, lang, numbers, workdir, groups, lay, cancelled, booklet)):
                results[id(s)] = r
        failed, moving = (set(), False)
        for s in state:
            r = results[id(s)]
            e = r['page'] or {}
            spilled = r['last'] != r['first']
            left_over = bool(s['split']) and r['right_page'] != r['first']
            if spilled or left_over:
                col = 0 if left_over or not s['split'] else 1
                if col == 0 and s['split']:
                    over = e['rb'] - e['rtop'] if e.get('rb') else NAT
                else:
                    over = _flow_height(r['next']) or NAT
                if col == 1:
                    s['lo'][0] = max(s['lo'][0] or 0, s['try'][0])
                s['hi'][col] = min(s['hi'][col], s['try'][col])
                if s['try'][col] <= L_MIN:
                    failed.add((s['i'], s['j']))
                    continue
                step = math.ceil((over + 3) / s['slopes'][col])
                s['try'][col] = max(L_MIN, min(s['try'][col] - step, s['hi'][col] - 1))
                if s['lo'][col] is not None:
                    s['try'][col] = max(s['try'][col], s['lo'][col])
                    if s['try'][col] >= s['hi'][col]:
                        s['try'][col] = s['lo'][col]
                moving = True
                continue
            for col in range(len(s['try'])):
                s['lo'][col] = max(s['lo'][col] or 0, s['try'][col])
                if s['split']:
                    bottom = e.get('lb') if col == 0 else e.get('rb')
                else:
                    bottom = e.get('rb') if e.get('rb') is not None else e.get('lb')
                slack = TARGET_BOTTOM - bottom if bottom is not None else 0
                if slack <= FILL_TOL or s['try'][col] >= L_CAP:
                    continue
                want = s['try'][col] + int((slack - 1.5) / s['slopes'][col])
                want = min(want, L_CAP, s['hi'][col] - 1)
                if want > s['try'][col]:
                    s['try'][col] = want
                    moving = True
        if failed:
            banned |= failed
            pages = _plan_pages(model, n, banned)
            if pages is None:
                break
            state = start(pages)
            continue
        if not moving:
            break
    groups, layout = ([], {})
    by_page = {}
    for s in state if pages else []:
        by_page.setdefault((s['i'], s['j']), {})[s['lang']] = s
    for (i, j), per in sorted(by_page.items()):
        if all((None not in s['lo'] for s in per.values())):
            gi = len(groups)
            groups.append(numbers[i:j])
            for lang, s in per.items():
                layout[gi, lang] = (s['split'], specs(s, 'lo'))
        else:
            for q in numbers[i:j]:
                gi = len(groups)
                groups.append([q])
                for lang in langs:
                    layout[gi, lang] = (None, [str(L_MIN)])
    if not groups or sum((len(g) for g in groups)) != n:
        raise RuntimeError(_oversize_message(oversized, single))
    return (groups, layout)
QUESTION_SENTINEL = '[[QUESTIONS]]'
SAMPLE_TEST_NO = '08'
SAMPLE_SUBJECT = 'Indian Polity (Part II)'
SAMPLE_SERIES = 'Prelims Test Series 1.0'
SAMPLE_BAND_SERIES = 'Prelims Test Series - 2027'
SAMPLE_TYPE = 'Full Length Test'
TARGET_RE = re.compile('^TARGET\\s*[-–—]\\s*20\\d\\d$')
TIME_EN_RE = re.compile('^Time\\s*:.*Total Marks\\s*:', re.S)
TIME_HI_RE = re.compile('^समय\\s*:.*पूर्णांक\\s*:', re.S)
EN_NUMBER_WORDS = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten']
HI_NUMBER_WORDS = ['शून्य', 'एक', 'दो', 'तीन', 'चार', 'पाँच', 'छह', 'सात', 'आठ', 'नौ', 'दस']

def _number_word(value, words):
    n = float(value)
    return words[int(n)] if n.is_integer() and n < len(words) else value

def _set_marks_per_question(p_el, text, per):
    runs = p_el.findall(qn('w:r'))

    def t_of(r):
        return ''.join((t.text or '' for t in r.findall(qn('w:t'))))

    def set_t(r, value):
        ts = r.findall(qn('w:t'))
        ts[0].text = value
        ts[0].set(qn('xml:space'), 'preserve')
        for t in ts[1:]:
            t.text = ''
    one = float(per) == 1
    if 'Each Question carries' in text:
        lead = next((i for i, r in enumerate(runs) if 'Each Question carries' in t_of(r)))
        for r in runs[lead + 1:]:
            if re.fullmatch('\\s*\\S+ marks?\\.\\s*', t_of(r)):
                word = _number_word(per, EN_NUMBER_WORDS)
                set_t(r, f" {word} mark{('' if one else 's')}.")
                return True
    elif 'प्रत्येक प्रश्न के लिए' in text:
        for i in range(len(runs) - 1, 1, -1):
            r = runs[i]
            if t_of(r).strip() == 'अंक':
                set_t(runs[i - 2], _number_word(per, HI_NUMBER_WORDS))
                for later in runs[i + 1:]:
                    if t_of(later).strip() in ('हैं।', 'है।'):
                        set_t(later, 'है।' if one else 'हैं।')
                return True
    return False
TEST_NO_RE = re.compile('(?<![A-Za-z0-9])test\\s*[-–—:]?\\s*0*(\\d{1,2})(?!\\d)', re.I)

def _shrink_to_hairline(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        ppr = p_el.makeelement(qn('w:pPr'), {})
        p_el.insert(0, ppr)
    for tag in ('w:spacing', 'w:rPr'):
        for old in ppr.findall(qn(tag)):
            ppr.remove(old)
    sp = parse_xml(f'<w:spacing {NS} w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>')
    rpr = parse_xml(f'<w:rPr {NS}><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>')
    later = {qn(t) for t in ('w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:sectPr', 'w:pPrChange')}
    nxt = next((c for c in ppr if c.tag in later), None)
    if nxt is None:
        ppr.append(sp)
    else:
        nxt.addprevious(sp)
    tail = next((c for c in ppr if c.tag in (qn('w:sectPr'), qn('w:pPrChange'))), None)
    if tail is None:
        ppr.append(rpr)
    else:
        tail.addprevious(rpr)

def _break_before_back_matter(sentinel):
    for el in sentinel.itersiblings():
        if el.tag != qn('w:p'):
            continue
        if not ''.join((t.text or '' for t in el.iter(qn('w:t')))).strip():
            _shrink_to_hairline(el)
            continue
        ppr = el.find(qn('w:pPr'))
        if ppr is None:
            ppr = el.makeelement(qn('w:pPr'), {})
            el.insert(0, ppr)
        if ppr.find(qn('w:pageBreakBefore')) is None:
            pos = sum((1 for c in ppr if c.tag in (qn('w:pStyle'), qn('w:keepNext'), qn('w:keepLines'))))
            ppr.insert(pos, ppr.makeelement(qn('w:pageBreakBefore'), {}))
        return

def _has_sect(el):
    ppr = el.find(qn('w:pPr')) if el.tag == qn('w:p') else None
    return ppr is not None and ppr.find(qn('w:sectPr')) is not None

def _drop_back_matter(doc, sentinel):
    body = doc.element.body
    close = next((el for el in sentinel.itersiblings() if _has_sect(el)))
    taken = []
    for el in list(close.itersiblings()):
        if el.tag == qn('w:sectPr'):
            continue
        if el.tag == qn('w:p'):
            if not _has_sect(el):
                taken.append(el)
            body.remove(el)
    sect = close.find(qn('w:pPr')).find(qn('w:sectPr'))
    body.replace(body.find(qn('w:sectPr')), sect)
    body.remove(close)
    return taken

def _arrange(doc, langs):
    if len(langs) > 1:
        return
    sentinel = _find_sentinel(doc)
    if sentinel is None:
        return
    hindi = _drop_back_matter(doc, sentinel)
    if langs != ('hi',):
        return

    def text(el):
        return ''.join((t.text or '' for t in el.iter(qn('w:t')))).strip()
    body = doc.element.body
    front = []
    for el in body:
        if el.tag == qn('w:p') and any((b.get(qn('w:type')) == 'page' for b in el.iter(qn('w:br')))):
            page_turn = el
            break
        front.append(el)
    breaks = [el for el in front if _has_sect(el)]
    for el in front:
        if el.tag == qn('w:p') and (not _has_sect(el)):
            body.remove(el)
    instr = next((i for i, p in enumerate(hindi) if text(p) == 'अनुदेश'))
    mail = next((i for i, p in enumerate(hindi) if text(p).startswith('If you have any queries')))
    for part, before in ((hindi[:instr], breaks[0]), (hindi[instr:mail], breaks[1]), (hindi[mail:], page_turn)):
        for p in part:
            before.addprevious(p)

def _open_booklet(langs):
    out = dt.open_template(TEMPLATE)
    _arrange(out, tuple(langs))
    return out

def _find_sentinel(doc):
    for p in doc.element.body.findall(qn('w:p')):
        if ''.join((t.text or '' for t in p.iter(qn('w:t')))).strip() == QUESTION_SENTINEL:
            return p
    return None

def _paragraph_offset(doc, before_el):
    count = 0
    for el in doc.element.body.iter(qn('w:p'), qn('w:tr')):
        if el is before_el:
            break
        if any((a.tag == qn('w:txbxContent') for a in el.iterancestors())):
            continue
        count += 1
    return count

def _set_para_text(p_el, text):
    runs = [r for r in p_el.findall(qn('w:r'))]
    if not runs:
        return False
    for r in runs[1:]:
        p_el.remove(r)
    keep = runs[0]
    for t in keep.findall(qn('w:t')):
        keep.remove(t)
    for br in keep.findall(qn('w:tab')):
        keep.remove(br)
    node = keep.makeelement(qn('w:t'), {})
    node.set(qn('xml:space'), 'preserve')
    node.text = text
    keep.append(node)
    return True

def _set_tabbed_text(p_el, left, right):
    side = 0
    first = [True, True]
    for el in (c for r in p_el.findall(qn('w:r')) for c in r if c.tag in (qn('w:t'), qn('w:tab'))):
        if el.tag == qn('w:tab'):
            side = 1
            continue
        el.text = (left, right)[side] if first[side] else ''
        el.set(qn('xml:space'), 'preserve')
        first[side] = False
    return side == 1

def _fill_test_identity(doc, source_path, notes, details=None):
    details = details or {}
    stem = os.path.splitext(os.path.basename(source_path))[0]
    m = TEST_NO_RE.search(stem)
    test_no = details.get('testno') or (m.group(1).zfill(2) if m else None)
    subject = details.get('subject')
    parts = [p.strip() for p in re.split('[_|]', stem) if p.strip()]
    for i, part in enumerate(parts if subject is None else []):
        if TEST_NO_RE.fullmatch(part) and i + 2 < len(parts):
            cand = parts[i + 2]
            if len(cand) > 4 and (not re.fullmatch('[A-Z]{2,5}\\s*\\d{3,5}', cand)):
                subject = cand
            break
    if subject is None:
        for part in parts:
            if re.search('polity|history|geograph|econom|science|environment|society|governance|csat|current', part, re.I):
                subject = part
                break
    if subject and (not details.get('subject')):
        subject = re.sub('\\s+part\\s+([IVX0-9]+)\\s*$', ' (Part \\1)', subject, flags=re.I)
    missing = []
    if test_no is None:
        test_no = '[NN]'
        missing.append('test number')
    if subject is None:
        subject = '[SUBJECT]'
        missing.append('subject')
    from .prelims_ab import series_line
    series = details.get('series')
    year = details.get('year')
    kind = details.get('type')
    time_ = details.get('time')
    marks = details.get('marks')
    per = details.get('permark')
    changed = 0
    for p in doc.element.body.findall(qn('w:p')):
        text = ''.join((t.text or '' for t in p.iter(qn('w:t')))).strip()
        if not text:
            continue
        new = None
        if text.startswith('Test ') and SAMPLE_SUBJECT in text:
            new = re.sub('0*' + SAMPLE_TEST_NO + '\\b', test_no, text, count=1)
            new = new.replace(SAMPLE_SUBJECT, subject)
        elif text == SAMPLE_SUBJECT:
            new = subject
        elif text == SAMPLE_SERIES and series:
            new = series
        elif text == SAMPLE_BAND_SERIES:
            new = series_line(details, default=SAMPLE_BAND_SERIES, sep=' - ')
        elif text == SAMPLE_TYPE and kind:
            new = f'{kind} Test'
        elif TARGET_RE.match(text) and year:
            new = re.sub('20\\d\\d', year, text)
        elif per and ('Each Question carries' in text or 'प्रत्येक प्रश्न के लिए' in text):
            if _set_marks_per_question(p, text, per):
                changed += 1
            continue
        elif (time_ or marks) and (TIME_EN_RE.match(text) or TIME_HI_RE.match(text)):
            t = time_ or re.search(':\\s*(\\d+)', text).group(1)
            mk = marks or re.search('(\\d+)\\s*$', text).group(1)
            if TIME_EN_RE.match(text):
                left, right = (f'Time: {t} Minutes', f'Total Marks: {mk}')
            else:
                left, right = (f'समय: {t} मिनट', f'पूर्णांक: {mk}')
            if _set_tabbed_text(p, left, right):
                changed += 1
            continue
        if new and new != text and _set_para_text(p, new):
            changed += 1
    if missing:
        notes.append('Cover and title lines: ' + ' and '.join(missing) + ' not typed and not found in the file name, left as a placeholder to type over (the raw paper does not name the test).')
    elif changed:
        notes.append(f'Cover and title lines set to Test {test_no}: {subject} ' + ('(subject as typed).' if details.get('subject') else '(read from the file name).'))
    typed = [label for key, label in (('series', 'series name'), ('type', 'test type'), ('marks', 'total marks'), ('permark', 'marks per question'), ('time', 'time'), ('year', 'target year')) if details.get(key)]
    if typed:
        notes.append('Cover set from the form: ' + ', '.join(typed) + '.')
    return changed

def build(en_path, hi_path, out_path, start_page=None, end_page=None, progress=lambda s, p: None, cancelled=lambda: False, details=None):
    notes = []
    details = details or {}
    langs = tuple((l for l, p in (('hi', hi_path), ('en', en_path)) if p))
    single = len(langs) == 1

    def read(path, label, pct):
        progress(f'Reading {label} paper', pct)
        doc, blocks = dt.slice_blocks(path, start_page=start_page, end_page=end_page, cancelled=cancelled)
        found = split_questions(blocks)
        if (start_page or end_page) and (not single):
            full_doc, all_blocks = dt.slice_blocks(path, cancelled=cancelled)
            full = split_questions(all_blocks)
            if len(full) > len(found):
                notes.append(f'{label}: the page range covered {len(found)} questions but the file holds {len(full)} - used all of them (the two languages paginate differently).')
                return (full_doc, full)
        return (doc, found)
    en_doc, en = read(en_path, 'English', 12) if en_path else (None, None)
    hi_doc, hi = read(hi_path, 'Hindi', 28) if hi_path else (None, None)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Matching questions', 45)
    if single:
        if not (en or hi):
            raise ValueError('Could not find numbered questions in the file. Check the start/end pages.')
    elif not en or not hi:
        raise ValueError('Could not find numbered questions in one of the files. Check the start/end pages.')
    en_by = {q['no']: q for q in en} if en_path else None
    hi_by = {q['no']: q for q in hi} if hi_path else None
    if single:
        numbers = sorted(en_by or hi_by)
    else:
        numbers = sorted(set(en_by) & set(hi_by))
        only_en = sorted(set(en_by) - set(hi_by))
        only_hi = sorted(set(hi_by) - set(en_by))
        if only_en:
            notes.append('Missing from the Hindi file: ' + ', '.join((f'Q{n}' for n in only_en)))
        if only_hi:
            notes.append('Missing from the English file: ' + ', '.join((f'Q{n}' for n in only_hi)))
        if not numbers:
            raise ValueError('The two files share no question numbers.')
    progress('Measuring page fit', 60)
    groups, layout = measure_groups(en_by, hi_by, en_doc, hi_doc, numbers, os.path.dirname(os.path.abspath(out_path)), cancelled, progress)
    progress('Building booklet', 75)
    out = _open_booklet(langs)
    source = en_path or hi_path
    from .prelims_ab import _replace_header_code
    _replace_header_code(out, source, notes, typed=details.get('code'))
    tail = _find_sentinel(out)
    if tail is None:
        anchors = dt.clear_body_keep_sections(out)
        place = anchors[0] if anchors else out.element.body.find(qn('w:sectPr'))
        _title_line(out, details.get('series') or '[TEST SERIES]', place, size_half=40)
        _title_line(out, details.get('subject') or '[TEST NAME]', place, size_half=36)
        notes.append('Title lines are placeholders - the raw files have no test series or test name.')
        tail = out.element.body.find(qn('w:sectPr'))
    else:
        _fill_test_identity(out, source, notes, details)
    first_block = True
    for gi, group in enumerate(groups):
        if cancelled():
            raise InterruptedError('stopped')
        for lang, table, src in (('hi', hi_by, hi_doc), ('en', en_by, en_doc)):
            if table is None:
                continue
            split, line = layout.get((gi, lang), (None, '259'))
            _emit_group_blocks(out, table, src, group, lang, tail, break_before=not first_block, line=line, split=split)
            first_block = False
    sentinel = _find_sentinel(out)
    if sentinel is not None:
        _break_before_back_matter(sentinel)
        sentinel.getparent().remove(sentinel)
    progress('Saving', 90)
    out.save(out_path)
    total, per = (details.get('marks'), details.get('permark'))
    if total and per and (abs(float(total) - len(numbers) * float(per)) > 1e-06):
        notes.append(f'Check the marks: {len(numbers)} questions x {per} = {len(numbers) * float(per):g}, but Total marks says {total}.')
    sizes = sorted({len(g) for g in groups})
    if single:
        notes.insert(0, f'{len(numbers)} questions in {LANG_LABEL[langs[0]]} on {len(groups)} pages ({min(sizes)}-{max(sizes)} questions per page, each question whole in one column, line spacing set per column so both columns reach the page foot).')
    else:
        notes.insert(0, f'{len(numbers)} questions in Hindi and English across {len(groups)} page pairs ({min(sizes)}-{max(sizes)} questions per page, each question whole in one column, line spacing set per column so both columns reach the page foot).')
    return (out_path, notes)

def process(input_path, workdir, variant='Bilingual', start_page=None, end_page=None, second_path=None, progress=lambda s, p: None, cancelled=lambda: False, details=None, **kw):
    if variant == 'English':
        en_path, hi_path = (input_path, None)
    elif variant == 'Hindi':
        en_path, hi_path = (None, input_path)
    else:
        if not second_path:
            raise ValueError('This category needs two files: the English paper and the Hindi paper.')
        en_path, hi_path = (input_path, second_path)
    os.makedirs(workdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(workdir, f'{stem}_Question Booklet_{variant}.docx')
    _, notes = build(en_path, hi_path, out_path, start_page=start_page, end_page=end_page, progress=progress, cancelled=cancelled, details=details)
    progress('Making the PDF', 95)
    pdf = dt.make_pdf_companion(out_path, notes)
    if pdf:
        dt.restore_original_jpegs(out_path, pdf)
    progress('Done', 100)
    return (out_path, notes)
