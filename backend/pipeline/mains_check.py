import collections
import re
import sys
HEADER_PT = 70
FOOTER_PT = 45
PAGE_FOOT_GAP = 45
INNER_GAP = 42
TOUCH_GAP = 1.5
TABLE_WIDTH_TOL = 3
CELL_PAD = 16
CELL_LINE_GAP = 12
DIAGRAM_MIN_DPI = 150
DIAGRAM_MAX_W = 0.6
DIAGRAM_MAX_H = 360
DIAGRAM_MIN_H = 60
BESIDE_SHARE = 0.45
MARGIN_SLACK = 8
COLOUR_TOL = 14
CONTENT_LOSS = 0.015
FILLS = ('E7E6E6', 'D9EAD3', 'E2EFD9', 'DEEAF6', 'FFF2CC', 'A8D08D', 'FBE4D5', 'FAE3D4', 'FFFFFF')
TEXT_COLOURS = ('000000', 'EE0000', 'C00000', '85200C', '920000')
BODY_SIZES = {'en': (10.0, 11.0), 'hi': (10.0, 11.0)}
FONT_FAMILIES = ('Cambria', 'Nirmala', 'Symbol', 'TimesNewRoman', 'Times New Roman', 'Aptos', 'Calibri', 'Arial', 'Wingdings', 'Mangal')
if sys.platform == 'darwin':
    FONT_FAMILIES += ('Caladea', 'Carlito', 'Noto Sans Devanagari', 'OpenSymbol')
LEFTOVER_RE = re.compile('\\(\\s*Answer\\s+in\\s+\\d+\\s+words?\\s*\\)|^\\s*(उत्तर|Answer)\\s*[:：]\\s*$|\\(\\s*सुपर\\s*प्रश्न\\s*\\)', re.I | re.M)
SPLIT_LABEL_RE = re.compile('\\((\\s*Words?\\s*:|\\s*\\d{1,2}\\s*(Marks|अंक)\\s*,)\\s*$', re.I)
COVER_LINE_RE = re.compile('^\\s*\\(\\s*[A-Z]{2,5}\\s*\\d{3,5}\\s*\\)\\s*$|^\\s*DAILY\\s+TEST\\s+\\d+\\s*$', re.I)
PLACEHOLDER_RE = re.compile('\\[(TEST NAME|SUBJECT|PAPER CODE|syllabus topic|remark)\\]')
QNUM_RE = re.compile('^(\\d{1,2})\\.$')
LABEL_RE = re.compile('\\(\\s*\\d{1,2}\\s*[^\\d\\s(),]{1,8}\\s*,\\s*\\d{2,3}\\s*[^\\d\\s()]{1,8}\\s*\\)')
STAMP_MAX_W = 80

def _hex(c):
    if isinstance(c, int):
        return '%06X' % c
    return '%02X%02X%02X' % tuple((int(round(v * 255)) for v in c[:3]))

def _near(colour, palette):
    r, g, b = (int(colour[i:i + 2], 16) for i in (0, 2, 4))
    for p in palette:
        pr, pg, pb = (int(p[i:i + 2], 16) for i in (0, 2, 4))
        if max(abs(r - pr), abs(g - pg), abs(b - pb)) <= COLOUR_TOL:
            return True
    return False

class _Page:

    def __init__(self, page):
        import fitz
        self.page = page
        self.h = page.rect.height
        self.w = page.rect.width
        self.lines, self.spans = ([], [])
        for b in page.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                txt = ''.join((s['text'] for s in l['spans']))
                if not txt.strip():
                    continue
                r = fitz.Rect(l['bbox'])
                if r.y0 < HEADER_PT or r.y1 > self.h - FOOTER_PT:
                    continue
                self.lines.append((r, txt, l['spans']))
                self.spans += [s for s in l['spans'] if s['text'].strip()]
        self.fills, rules = ([], [])
        for dr in page.get_drawings():
            r = dr['rect']
            if r.y0 < HEADER_PT - 5:
                continue
            if dr.get('fill') is not None and r.width > 30 and (r.height > 5):
                self.fills.append((r, _hex(dr['fill'])))
            if dr.get('color') is not None or (dr.get('fill') is not None and (r.width < 3 or r.height < 3)):
                rules.append(fitz.Rect(r))
        regions = []
        for r in sorted(rules, key=lambda x: (x.y0, x.x0)):
            grown = fitz.Rect(r.x0 - 1.5, r.y0 - 1.5, r.x1 + 1.5, r.y1 + 1.5)
            hit = [g for g in regions if g['rect'].intersects(grown)]
            for g in hit:
                regions.remove(g)
            rect = fitz.Rect(r)
            ys = [r.y0, r.y1] if r.height < 3 or r.width > 150 else []
            xs = [r.x0] if r.width < 3 and r.height > 5 else []
            for g in hit:
                rect |= g['rect']
                ys += g['ys']
                xs += g['xs']
            regions.append({'rect': rect, 'ys': ys, 'xs': xs})
        regions = [g for g in regions if g['rect'].width > 150 and g['rect'].height > 15]
        self.boxes = [g['rect'] for g in regions]
        self.cols = {}
        for g in regions:
            inner = sorted({round(x) for x in g['xs'] if g['rect'].x0 + 4 < x < g['rect'].x1 - 4})
            self.cols[id(g['rect'])] = len(inner) + 1
        self.rows = {}
        for g in regions:
            ys = []
            for y in sorted(g['ys']):
                if not ys or y - ys[-1] > 3:
                    ys.append(y)
            self.rows[id(g['rect'])] = ys
        self.images = []
        for im in page.get_image_info():
            r = fitz.Rect(im['bbox'])
            if r.y0 < HEADER_PT - 5 or r.height < 20:
                continue
            self.images.append((r, im['width'], im['height']))

    def items(self):
        return [l[0] for l in self.lines] + [r for r, _, _ in self.images] + self.boxes

    def top(self):
        return min((r.y0 for r in self.items()), default=None)

    def bottom(self):
        return max((r.y1 for r in self.items()), default=None)

def _column(pages):
    lefts = collections.Counter((round(r.x0) for p in pages for r, _, _ in p.lines))
    rights = collections.Counter((round(r.x1) for p in pages for r, _, _ in p.lines))
    left = min((x for x, n in lefts.most_common(6)))
    right = max((x for x, n in rights.most_common(6)))
    return (left, right)

def _rule_page_foot(pages, first, issues):
    full = max((p.bottom() or 0 for p in pages[first:]))
    for i in range(first, len(pages) - 1):
        p, nxt = (pages[i], pages[i + 1])
        if p.bottom() is None:
            continue
        gap = full - p.bottom()
        if gap <= PAGE_FOOT_GAP:
            continue
        top = nxt.top() or HEADER_PT
        unit = 30.0
        for r in nxt.boxes:
            if r.y0 < top + 25:
                ys = [y for y in nxt.rows[id(r)] if y > r.y0 + 3]
                unit = max(unit, (ys[1] if len(ys) >= 2 else r.y1) - top)
        for im, _, _ in nxt.images:
            if im.y0 < top + 25 and im.height >= DIAGRAM_MIN_H:
                unit = max(unit, im.y1 - top)
        first_line = min(nxt.lines, key=lambda l: l[0].y0) if nxt.lines else None
        if first_line and QNUM_RE.match(first_line[1].split()[0] if first_line[1].split() else ''):
            below = [r for r in nxt.boxes if r.y0 > first_line[0].y0]
            end = min(below, key=lambda r: r.y0).y1 if below else first_line[0].y1 + 30
            unit = max(unit, end - top + 60)
        if unit < gap - 6:
            issues.append((i + 1, 'page-foot gap', f'{gap:.0f} pt empty at the page foot - the next page starts with a block of {unit:.0f} pt that would fit'))

def _rule_inner_gaps(pages, first, issues):
    for i in range(first, len(pages)):
        items = sorted(pages[i].items(), key=lambda r: r.y0)
        cur = None
        for r in items:
            if cur is not None and r.y0 - cur > INNER_GAP:
                issues.append((i + 1, 'empty band', f'{r.y0 - cur:.0f} pt empty band at y {cur:.0f}'))
            cur = r.y1 if cur is None else max(cur, r.y1)

def _rule_touching(pages, first, issues):
    for i in range(first, len(pages)):
        p = pages[i]
        for b in p.boxes:
            inside = [o for o in p.boxes if o is not b and o.contains(b)]
            if inside:
                continue
            for r, txt, _ in p.lines:
                if r.x1 < b.x0 or r.x0 > b.x1 or b.contains(r):
                    continue
                if any((o.contains(r) for o in p.boxes)):
                    continue
                above = b.y0 - r.y1
                below = r.y0 - b.y1
                if -2 < above < TOUCH_GAP or -2 < below < TOUCH_GAP:
                    issues.append((i + 1, 'touching', f"text '{txt.strip()[:30]}' touches a box / table rule"))
                    break

def _rule_box_padding(pages, first, issues):
    for i in range(first, len(pages)):
        p = pages[i]
        flagged = set()
        for b in p.boxes:
            ys = p.rows[id(b)]
            for k in range(len(ys) - 1):
                y0, y1 = (ys[k], ys[k + 1])
                if y1 - y0 < 8:
                    continue
                ls = sorted((l for l, _, _ in p.lines if y0 - 1 <= (l.y0 + l.y1) / 2 <= y1 + 1 and b.x0 - 2 <= l.x0 and (l.x1 <= b.x1 + 2)), key=lambda l: l.y0)
                if not ls:
                    continue
                pad = max(ls[0].y0 - y0, y1 - max((l.y1 for l in ls)))
                inner, cur = (0.0, None)
                for l in ls:
                    if cur is not None:
                        inner = max(inner, l.y0 - cur)
                    cur = l.y1 if cur is None else max(cur, l.y1)
                if pad > CELL_PAD and id(b) not in flagged:
                    issues.append((i + 1, 'box padding', f"{pad:.0f} pt empty inside a box / table row (around '{[t for l, t, _ in p.lines if l == ls[0]][0].strip()[:25]}')"))
                    flagged.add(id(b))
                elif inner > CELL_LINE_GAP and id(b) not in flagged:
                    issues.append((i + 1, 'box padding', f'blank line ({inner:.0f} pt) between two lines inside a box'))
                    flagged.add(id(b))

def _rule_table_width(pages, first, issues):
    width = max((p.w for p in pages))
    boxes = [(i, b, p.cols[id(b)]) for i in range(first, len(pages)) for p in [pages[i]] for b in p.boxes if b.width > 0.6 * (width - 120)]
    if not boxes:
        return
    common = collections.Counter((round(b.width) for _, b, _ in boxes)).most_common(1)[0][0]
    for i, b, cols in boxes:
        if cols >= 2 and abs(b.width - common) > TABLE_WIDTH_TOL:
            issues.append((i + 1, 'table width', f'a table is {b.width:.0f} pt wide, the boxes {common} pt'))

def _rule_colours(pages, first, issues):
    bad_fill, bad_text = (collections.Counter(), collections.Counter())
    for i, p in enumerate(pages):
        for r, c in p.fills:
            if not _near(c, FILLS):
                bad_fill[i + 1, c] += 1
        for s in p.spans:
            c = _hex(s['color'])
            if not _near(c, TEXT_COLOURS):
                bad_text[i + 1, c] += len(s['text'])
    for (pg, c), _ in bad_fill.items():
        issues.append((pg, 'colour', f'fill #{c} is not a house colour'))
    for (pg, c), n in bad_text.items():
        if n >= 3:
            issues.append((pg, 'colour', f'text in #{c} is not a house colour'))

def _rule_fonts(pages, first, lang, issues):
    sizes = BODY_SIZES.get(lang, (10.0, 11.0))
    for i in range(first, len(pages)):
        odd_size, odd_font = (collections.Counter(), collections.Counter())
        for s in pages[i].spans:
            if not any((f.replace(' ', '') in s['font'].replace(' ', '') for f in FONT_FAMILIES)):
                odd_font[s['font']] += len(s['text'])
            if not any((abs(s['size'] - z) <= 0.3 for z in sizes)) and s['size'] > 7:
                odd_size[round(s['size'], 1)] += len(s['text'].strip())
        for f, n in odd_font.items():
            if n >= 3:
                issues.append((i + 1, 'font', f'font {f} is not a house font'))
        for z, n in odd_size.items():
            if n >= 3:
                issues.append((i + 1, 'font', f"{n} characters at {z} pt (body text is {' / '.join((str(x) for x in sizes))} pt)"))

def _rule_diagrams(pages, first, left, right, issues):
    width = right - left
    for i in range(first, len(pages)):
        p = pages[i]
        for r, px_w, px_h in p.images:
            if r.height < DIAGRAM_MIN_H:
                continue
            if r.x0 >= right - 10 and r.width < STAMP_MAX_W:
                continue
            dpi = min(px_w / (r.width / 72), px_h / (r.height / 72))
            if dpi < DIAGRAM_MIN_DPI:
                issues.append((i + 1, 'image quality', f'diagram printed at {dpi:.0f} dpi (blurry; >= {DIAGRAM_MIN_DPI})'))
            if r.width > DIAGRAM_MAX_W * width + 2 and r.width < width * 0.9:
                issues.append((i + 1, 'image size', f'diagram {r.width / 72 * 2.54:.1f} cm wide - wider than {DIAGRAM_MAX_W:.0%} of the text column'))
            if r.height > DIAGRAM_MAX_H:
                issues.append((i + 1, 'image size', f'diagram {r.height / 72 * 2.54:.1f} cm tall (max {DIAGRAM_MAX_H / 72 * 2.54:.1f} cm)'))
            if r.x0 < left - MARGIN_SLACK or r.x1 > right + MARGIN_SLACK:
                issues.append((i + 1, 'image position', f'diagram runs {max(left - r.x0, r.x1 - right):.0f} pt outside the text column'))
            over = [txt for l, txt, _ in p.lines if (l & r).height > 2 and (l & r).width > 4]
            if over:
                issues.append((i + 1, 'text over image', f"text runs over a diagram ('{over[0].strip()[:30]}')"))
            if r.width < width * 0.62:
                beside = [l for l, _, _ in p.lines if l.y0 < r.y1 - 2 and l.y1 > r.y0 + 2 and (l.x1 <= r.x0 + 2 or l.x0 >= r.x1 - 2)]
                covered = sum((min(l.y1, r.y1) - max(l.y0, r.y0) for l in beside))
                below = [l for l, _, _ in p.lines if l.y0 >= r.y1]
                if covered < BESIDE_SHARE * r.height and below:
                    issues.append((i + 1, 'text wrap', f'no text beside a narrow diagram ({covered / r.height:.0%} of its height) - it stands alone on its lines'))

def _rule_text(pages, first, left, issues, n_questions=None):
    nums, labels = ([], 0)
    body_text = []
    for i in range(first, len(pages)):
        for r, txt, spans in pages[i].lines:
            body_text.append((i + 1, txt))
            words = txt.split()
            if words and QNUM_RE.match(words[0]) and spans and ('Bold' in spans[0]['font']) and (r.x0 <= left + 4):
                nums.append((i + 1, int(QNUM_RE.match(words[0]).group(1))))
            labels += len(LABEL_RE.findall(txt))
    seq = [n for _, n in nums]
    if seq and seq != list(range(1, len(seq) + 1)):
        issues.append((nums[0][0], 'numbering', f'questions numbered {seq} - expected 1..{len(seq)}'))
    if n_questions is not None and seq and (len(seq) != n_questions):
        issues.append((None, 'numbering', f'{len(seq)} question numbers printed, {n_questions} questions in the booklet'))
    if seq and labels < len(seq):
        issues.append((None, 'marks label', f"{len(seq) - labels} question(s) without a '(N Marks, W Words)' label"))
    for pg, txt in body_text:
        m = LEFTOVER_RE.search(txt)
        if m:
            issues.append((pg, 'leftover', f"raw-file text left in: '{m.group(0).strip()}'"))
        if SPLIT_LABEL_RE.search(txt):
            issues.append((pg, 'split label', f"a label breaks over two lines: '{txt.strip()[-25:]}'"))
        if first and COVER_LINE_RE.match(txt):
            issues.append((pg, 'leftover', f"cover line '{txt.strip()}' printed again among the answers"))
    for i, p in enumerate(pages):
        for _, txt, _ in p.lines:
            m = PLACEHOLDER_RE.search(txt)
            if m:
                issues.append((i + 1, 'placeholder', f'{m.group(0)} still to be typed'))

def check_pdf(pdf_path, lang='en', cover=True, n_questions=None):
    import fitz
    doc = fitz.open(pdf_path)
    try:
        pages = [_Page(p) for p in doc]
    finally:
        pass
    first = 1 if cover else 0
    content = [p for p in pages[first:] if p.lines]
    if not content:
        doc.close()
        return [(None, 'empty', 'no text found in the booklet')]
    left, right = _column(content)
    issues = []
    if cover and len(pages) > 1:
        lines = sorted(pages[1].lines, key=lambda l: l[0].y0)
        opens = any((QNUM_RE.match((t.split() or [''])[0]) for _, t, _ in lines[:3]))
        if not opens:
            issues.append((2, 'cover', 'the cover runs onto page 2 (question 1 does not open page 2)'))
    _rule_page_foot(pages, first, issues)
    _rule_inner_gaps(pages, first, issues)
    _rule_touching(pages, first, issues)
    _rule_box_padding(pages, first, issues)
    _rule_table_width(pages, first, issues)
    _rule_colours(pages, first, issues)
    _rule_fonts(pages, first, lang, issues)
    _rule_diagrams(pages, first, left, right, issues)
    _rule_text(pages, first, left, issues, n_questions)
    doc.close()
    return issues
_WORD_RE = re.compile('[A-Za-zऀ-ॿ]{3,}')
_RECAST = {'answer', 'words', 'marks', 'word', 'प्रश्न', 'सुपर', 'उत्तर', 'अंक', 'शब्द', 'शब्दों', 'srijan', 'flt'}

def _docx_words(path, drop_red=True):
    import zipfile
    from lxml import etree
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    root = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    words = collections.Counter()
    for r in root.iter(W + 'r'):
        hl = r.find(f'{W}rPr/{W}highlight')
        if drop_red and hl is not None and (hl.get(W + 'val') == 'red'):
            continue
        txt = ''.join((t.text or '' for t in r.iter(W + 't')))
        for w in _WORD_RE.findall(txt):
            if w.lower() not in _RECAST:
                words[w.lower()] += 1
    return words
_RAW_Q_RE = re.compile('^\\s*(?:\\(\\s*(?:सुपर\\s*प्रश्न|super\\s*question)\\s*\\)\\s*)?(?:[0-9A-Za-z()/\\- ]{0,40}?\\s)?(?:Q|प्रश्न|प्र\\.)\\s*(?:\\.\\s*\\d{1,3}(?!\\d)|\\d{1,3}\\s*[.):])', re.I)

def count_questions(input_docx):
    import zipfile
    from lxml import etree
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    root = etree.fromstring(zipfile.ZipFile(input_docx).read('word/document.xml'))
    n = 0
    for p in root.iter(W + 'p'):
        if any((a.tag == W + 'tbl' for a in p.iterancestors())):
            continue
        txt = ''.join((t.text or '' for t in p.iter(W + 't'))).strip()
        if len(txt) > 25 and _RAW_Q_RE.match(txt):
            n += 1
    return n

def check_content(input_docx, output_docx):
    src, out = (_docx_words(input_docx), _docx_words(output_docx, drop_red=False))
    missing = src - out
    total = sum(src.values()) or 1
    lost = sum(missing.values())
    if lost / total > CONTENT_LOSS:
        sample = ', '.join((w for w, _ in missing.most_common(6)))
        return [(None, 'content', f'{lost} of {total} words of the raw file are missing ({lost / total:.1%}), e.g. {sample}')]
    return []
FIX_RULES = ('page-foot gap', 'empty band', 'touching', 'box padding', 'colour', 'font', 'image quality', 'image size', 'image position', 'text over image', 'text wrap', 'numbering', 'marks label', 'leftover', 'content', 'empty')

def as_notes(issues, limit=10):
    fixes = [i for i in issues if i[1] != 'placeholder']
    if not fixes:
        return ['Format check passed (gaps, page feet, boxes and tables, colours, fonts, diagrams, text wrap, numbering, labels, content).']
    out = [f'Format check: {len(fixes)} thing(s) to look at.']
    for pg, rule, msg in sorted(fixes, key=lambda x: x[0] or 0)[:limit]:
        out.append(f'Check page {pg}: {msg} [{rule}]' if pg else f'Check: {msg} [{rule}]')
    if len(fixes) > limit:
        out.append(f'... and {len(fixes) - limit} more.')
    return out

def run(input_docx, output_docx, pdf_path, notes, lang='en', cover=True):
    try:
        issues = check_pdf(pdf_path, lang=lang, cover=cover, n_questions=count_questions(input_docx))
        issues += check_content(input_docx, output_docx)
        notes.extend(as_notes(issues))
        return issues
    except Exception as e:
        notes.append(f'Format check could not run ({type(e).__name__}: {e}).')
        return None
