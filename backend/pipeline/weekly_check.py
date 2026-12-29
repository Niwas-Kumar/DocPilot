import argparse
from collections import Counter
import json
import hashlib
from pathlib import Path
import re
import unicodedata
import fitz
from docx.oxml.ns import qn
from . import weekly_rules as rules
from ..weekly_source import APPROACH, in_fallback, run_pictures, text, textbox_line

def compact(value):
    return ''.join((c for c in unicodedata.normalize('NFKC', value).lower() if c.isalnum()))

def _marks_only(word):
    return bool(word) and all((unicodedata.category(c).startswith('M') for c in word))

def visible_text(p):
    result = []
    for r in p.iter(qn('w:r')):
        if any((a.tag in (qn('w:del'), qn('w:moveFrom')) for a in r.iterancestors())):
            continue
        if any((x.get(qn('w:val')) == 'red' for x in r.findall('./' + qn('w:rPr') + '/' + qn('w:highlight')))):
            continue
        if in_fallback(r):
            continue
        if textbox_line(r):
            result.append(' ')
        result.extend((t.text or '' if t.tag == qn('w:t') else ' ' for t in r.iter(qn('w:t'), qn('w:tab'), qn('w:br'), qn('w:cr')) if t.getparent() is not None and next(t.iterancestors(qn('w:r'))) is r))
    return ''.join(result)

def expected_fragments(question, with_context=False):
    yield ((question.stem, False) if with_context else question.stem)
    for block in question.blocks:
        for p in [block] if block.tag == qn('w:p') else block.iter(qn('w:p')):
            value = re.sub('^\\s*ans(?:wer)?\\s*(?::\\s*|$)', '', visible_text(p).strip(), flags=re.I)
            if not value or compact(value) in ('answer', 'introduction', 'body', 'conclusion') or APPROACH.match(value):
                continue
            yield ((value, block.tag == qn('w:tbl')) if with_context else value)

def tokens(value):
    value = unicodedata.normalize('NFKC', value).lower().replace('\xad', '-').replace('\u200b', '')
    return re.findall('[^\\W_]+', value)

def _ordered_words(fragment, actual):
    remaining = iter(actual)
    return all((any((word == candidate for candidate in remaining)) for word in tokens(fragment)))

def _picture_key(pix):
    if pix.colorspace is not None and pix.colorspace.n not in (1, 3):
        pix = fitz.Pixmap(fitz.csRGB, pix)
    samples = pix.samples
    return (pix.width, pix.height, hashlib.sha256(samples).hexdigest(), pix.n, samples if pix.alpha else b'')

def _missing_pictures(required, actual):
    missing = required - actual
    available = actual - required
    for key, count in list(missing.items()):
        if not key[4]:
            continue
        for other in list(available):
            if not available[other] or key[:2] != other[:2] or key[3] != other[3] or (not other[4]):
                continue
            if all((a == b if (i + 1) % key[3] == 0 else abs(a - b) <= 2 for i, (a, b) in enumerate(zip(key[4], other[4])))):
                matched = min(count, available[other])
                missing[key] -= matched
                count -= matched
                available[other] -= matched
                if not count:
                    break
    return +missing

def _source_pictures(question, source):
    result = Counter()
    for block in question.blocks:
        for run in block.iter(qn('w:r')):
            for picture in run_pictures(run):
                rid = picture.get(qn('r:embed')) or picture.get(qn('r:id'))
                if rid and rid in source.doc.part.rels:
                    result[_picture_key(fitz.Pixmap(source.doc.part.rels[rid].target_part.blob))] += 1
    return result

def _pdf_pictures(pdf, start, end):
    result = Counter()
    for i in range(start, end):
        for im in pdf[i].get_image_info(xrefs=True):
            if not im['xref']:
                continue
            pix = fitz.Pixmap(pdf, im['xref'])
            mask = pdf.xref_get_key(im['xref'], 'SMask')[1]
            if mask.endswith(' R'):
                if pix.alpha:
                    pix = fitz.Pixmap(pix, 0)
                pix = fitz.Pixmap(pix, fitz.Pixmap(pdf, int(mask.split()[0])))
            result[_picture_key(pix)] += 1
    return result

def _number(page, kind):
    box = fitz.Rect(540 if kind == 'answers' else 565, 28, 612, 49)
    return ''.join(page.get_textbox(box).split())

def _question_number(page, kind):
    if kind == 'questions':
        m = re.search('Que\\.\\s*(\\d+)', page.get_textbox(fitz.Rect(0, 72, 72, 120)))
        return int(m[1]) if m and 'cont.' not in page.get_textbox(fitz.Rect(0, 72, 72, 120)) else None
    for word in page.get_text('words'):
        if 40 <= word[0] <= 45 and 64 <= word[1] <= 76:
            m = re.fullmatch('(\\d+)\\.', word[4])
            if m:
                return int(m[1])
    return None

def _spans(page):
    return [s for b in page.get_text('dict')['blocks'] if 'lines' in b for line in b['lines'] for s in line['spans'] if s['text'].strip()]

def _script_span(span, spans):
    if span['size'] < 7.5:
        return False
    x0, x1, value = (span['bbox'][0], span['bbox'][2], span['text'])
    row = [s for s in spans if s is not span and abs(s['size'] - span['size']) < 0.5 and (abs(s['origin'][1] - span['origin'][1]) < 0.5)]
    grew = True
    while grew:
        grew = False
        for s in row:
            if abs(s['bbox'][0] - x1) < 1.5 or abs(s['bbox'][2] - x0) < 1.5:
                x0, x1, value = (min(x0, s['bbox'][0]), max(x1, s['bbox'][2]), value + s['text'])
                row.remove(s)
                grew = True
                break
    if len(value.strip()) > rules.LIMITS['max_script_chars']:
        return False
    return any((9.5 <= other['size'] <= 12.2 and 1 <= abs(span['origin'][1] - other['origin'][1]) <= 5 and (min(abs(x0 - other['bbox'][2]), abs(x1 - other['bbox'][0])) < 3) for other in spans))

def _rules(page):
    for drawing in page.get_drawings():
        rect = drawing['rect']
        if drawing.get('fill') is not None and rect.width <= 2:
            yield ('v', rect.x0, rect.y0, rect.y1)
        for item in drawing['items']:
            if item[0] == 'l':
                a, b = item[1:3]
                if abs(a.x - b.x) < 0.1:
                    yield ('v', a.x, min(a.y, b.y), max(a.y, b.y))
                elif abs(a.y - b.y) < 0.1:
                    yield ('h', a.y, min(a.x, b.x), max(a.x, b.x))

def _body_lines(page):
    out = []
    for b in page.get_text('dict')['blocks']:
        for line in b.get('lines', ()):
            value = ''.join((s['text'] for s in line['spans'])).strip()
            x0, y0, x1, y1 = line['bbox']
            if value and 65 < y0 < 745 and (x0 < 535):
                out.append((x0, y0, x1, y1, value))
    return out

def _figures(page, images):
    return [im for im in images if im['bbox'][1] > 65 and im['bbox'][3] < 746 and (im['bbox'][3] - im['bbox'][1] >= 40) and (im['bbox'][2] - im['bbox'][0] >= 40) and ((im['width'], im['height']) not in ((525, 128), (74, 68), (517, 71))) and (im['width'] != 693)]
OPEN_END = re.compile('[A-Za-z0-9,]$')

def _figure_issues(pdf, i, page, images):
    issues = []
    lines = _body_lines(page)
    for im in _figures(page, images):
        x0, y0, x1, y1 = im['bbox']
        above = [ln for ln in lines if ln[3] <= y0 + 2]
        below = [ln for ln in lines if ln[3] >= y1 - 2 and ln[1] > y0 + 2]
        before = max(above, key=lambda ln: ln[3])[4] if above else ''
        if not above and y0 < 140 and (i > 0):
            previous = _body_lines(pdf[i - 1])
            before = max(previous, key=lambda ln: ln[3])[4] if previous else ''
        after = min(below, key=lambda ln: ln[1])[4] if below else ''
        beside = [ln for ln in lines if ln[1] < y1 - 15 and ln[3] > y0 + 2]
        if not beside and before and after and OPEN_END.search(before) and after[:1].islower():
            issues.append(('image_splits_sentence', f'A diagram interrupts a sentence ("…{before[-30:]}" / "{after[:30]}…").'))
        if not beside and x1 - x0 < 380 and (abs((x0 + x1) / 2 - 306) > 30):
            issues.append(('image_stranded', 'A diagram sits at the side of the page with an empty band beside it.'))
    return issues

def _unclipped_spans(page):
    flags = fitz.TEXTFLAGS_RAWDICT & ~fitz.TEXT_MEDIABOX_CLIP
    raw = page.get_text('rawdict', flags=flags, clip=fitz.INFINITE_RECT())
    return [span for block in raw['blocks'] for line in block.get('lines', ()) for span in line['spans']]
CLIP_OP = re.compile(b'(?<![A-Za-z])W\\*?(\\s+)n(?![A-Za-z])')
PAINT_OP = re.compile(b'(?<!\\S)(?:[fF]\\*?|[bB]\\*?|[sS])(?!\\S)')
SHADE_OP = re.compile(b'/[^\\s/\\[\\]()<>]+\\s+sh(?!\\S)')

def _text_ink(doc):
    streams = set()
    for page in doc:
        streams.update(page.get_contents())
    for x in range(1, doc.xref_length()):
        kind = doc.xref_get_key(x, 'Subtype')[1]
        if kind == '/Form':
            streams.add(x)
        elif kind == '/Image':
            for key in ('Filter', 'DecodeParms', 'ColorSpace', 'SMask', 'Mask', 'Decode', 'Intent'):
                doc.xref_set_key(x, key, 'null')
            for key, value in (('Width', '1'), ('Height', '1'), ('BitsPerComponent', '1'), ('ImageMask', 'true')):
                doc.xref_set_key(x, key, value)
            doc.update_stream(x, b'\xff', compress=False)
    for x in streams:
        data = doc.xref_stream(x)
        if data:
            new = SHADE_OP.sub(b'', PAINT_OP.sub(b'n', data))
            if new != data:
                doc.update_stream(x, new)
    return doc

def _unclipped(path, text_only=False):
    doc = fitz.open(path)
    if text_only:
        _text_ink(doc)
    streams = set()
    for page in doc:
        streams.update(page.get_contents())
    for x in range(1, doc.xref_length()):
        if doc.xref_get_key(x, 'Subtype')[1] == '/Form':
            doc.xref_set_key(x, 'BBox', '[-5000 -5000 5000 5000]')
            streams.add(x)
    for x in streams:
        data = doc.xref_stream(x)
        new = CLIP_OP.sub(b'\\1n', data) if data else data
        if new != data:
            doc.update_stream(x, new)
    return doc

def _text_pages(path):
    return (_text_ink(fitz.open(path)), _unclipped(path, text_only=True))

def _cut_lines(page, free_page, dpi=100, shown_page=None):
    from PIL import Image, ImageChops

    def gray(p):
        pm = p.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
        return Image.frombytes('L', (pm.width, pm.height), pm.samples)
    shown, full = (gray(shown_page or page), gray(free_page))
    extra = ImageChops.subtract(shown, full).point(lambda v: 255 if v > 80 else 0)
    if extra.getbbox() is None:
        return []
    k, cut = (dpi / 72, [])
    for block in page.get_text('dict')['blocks']:
        for line in block.get('lines', ()):
            r = fitz.Rect(line['bbox'])
            if r.is_empty or not ''.join((s['text'] for s in line['spans'])).strip():
                continue
            box = (max(0, int((r.x0 - 4) * k)), max(0, int((r.y0 - 8) * k)), min(extra.width, int((r.x1 + 6) * k)), min(extra.height, int((r.y1 + 6) * k)))
            if box[2] <= box[0] or box[3] <= box[1]:
                continue
            zone = extra.crop(box)
            if zone.getbbox() is None:
                continue
            w, h = zone.size
            px = [v > 0 for v in zone.getdata()]
            cols = {x for x in range(w) if sum(px[x::w]) > 0.6 * h}
            rows = {y for y in range(h) if sum(px[y * w:(y + 1) * w]) > 0.6 * w}
            n = sum((1 for i, v in enumerate(px) if v and i % w not in cols and (i // w not in rows)))
            if n > 3:
                cut.append((r, ''.join((s['text'] for s in line['spans'])).strip()))
    return cut

def _title_gaps(page):
    ys = sorted({round(item[1].y, 1) for d in page.get_drawings() if d.get('color') and all((abs(a - b) < 0.02 for a, b in zip(d['color'], (0.267, 0.447, 0.769)))) for item in d['items'] if item[0] == 'l' and abs(item[1].y - item[2].y) < 0.1 and (abs(item[1].x - item[2].x) > 400) and (item[1].y < 150)})
    if len(ys) != 2:
        return None
    half, dpi = (0.48, 300)
    top, bottom = (ys[0] + half, ys[1] - half)
    pm = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY, clip=fitz.Rect(45, top + 0.5, 465, bottom - 0.5))
    rows = [y for y in range(pm.height) if min(pm.samples[y * pm.width:(y + 1) * pm.width]) < 128]
    if not rows:
        return None
    k = dpi / 72
    return (top + 0.5 + rows[0] / k - top, bottom - (top + 0.5 + (rows[-1] + 1) / k))

def _approach_frame(page):
    frames = [d for d in page.get_drawings() if d['rect'].width > 400 and 0.6 < d['rect'].height < 1.4 and (d['rect'].y0 > 65) and d.get('fill')]
    green = tuple((int(rules.APPROACH['color'][j:j + 2], 16) / 255 for j in (1, 3, 5)))
    return any((all((abs(a - b) < 0.005 for a, b in zip(d['fill'], green))) and abs(d['rect'].height - rules.APPROACH['rule']) < 0.15 for d in frames))

def check_pdf(path, kind, manifest=None, closing=True, hindi=False):
    issues, metrics = ([], [])

    def issue(code, page, message, severity='error'):
        issues.append({'code': code, 'page': page, 'severity': severity, 'message': message})
    shown_text, free = _text_pages(path)
    with fitz.open(path) as pdf, shown_text, free:
        if not pdf.page_count:
            issue('empty_pdf', 0, 'The PDF has no pages.')
        detected = []
        for i, page in enumerate(pdf):
            number = i + 1
            role = manifest[i] if manifest and i < len(manifest) else {}
            words = [w for w in page.get_text('words') if w[4].strip()]
            content = page.get_text()
            if abs(page.rect.width - 612) > 0.1 or abs(page.rect.height - 792) > 0.1:
                issue('paper_size', number, 'Page must be US Letter (612 x 792 pt).')
            if _number(page, kind) != str(number):
                issue('page_number', number, 'Running page number is missing, repeated or out of sequence.')
            if '\x00' in content or '�' in content:
                issue('missing_glyph', number, 'Text contains a missing/replacement glyph.')
            images = page.get_image_info()
            if kind == 'questions' and i == 0:
                outer = fitz.Rect(rules.COVER['outline'])
                half = rules.COVER['outline_width'] / 2
                for d in page.get_drawings():
                    fill = d.get('fill')
                    rect = d['rect']
                    if fill and rect.width > 400 and (100 < rect.y0 < 150) and all((abs(a - b) < 0.015 for a, b in zip(fill, rules.COVER['blue']))):
                        stroke = (d.get('width') or 0) / 2 if d.get('color') else 0
                        if rect.x0 - stroke < outer.x0 + half - 0.02 or rect.x1 + stroke > outer.x1 - half + 0.02:
                            issue('cover_band_bounds', number, 'Blue title fill overlaps or escapes the black cover outline.')
            if not any((im['bbox'][1] < 130 and 140 <= im['bbox'][2] - im['bbox'][0] <= 190 for im in images)):
                issue('logo', number, 'The reference header logo is missing.')
            for w in words:
                if w[0] < -1 or w[1] < -1 or w[2] > page.rect.width + 1 or (w[3] > page.rect.height + 1):
                    issue('off_page', number, f'Text is outside the page: {w[4][:45]}')
                    break
            if any((s['bbox'][0] < -2 or s['bbox'][1] < -2 or s['bbox'][2] > 614 or (s['bbox'][3] > 794) for s in _unclipped_spans(page) if s.get('alpha', 255) != 0 and any((not c['c'].isspace() for c in s['chars'])))):
                issue('clipped_text', number, 'A text drawing extends beyond the physical page.')
            for rect, value in _cut_lines(page, free[i], shown_page=shown_text[i])[:3]:
                issue('cut_text', number, f'Part of a text line is cut off (near y={rect.y0:.0f}pt, x={rect.x0:.0f}-{rect.x1:.0f}pt). Give the text more room.')
            if kind == 'answers' and (not closing) and (i == 0):
                gaps = _title_gaps(page)
                if gaps and abs(gaps[0] - gaps[1]) > 1.5:
                    issue('title_off_centre', number, f'The title is not centred between its blue rules ({gaps[0]:.1f}pt above, {gaps[1]:.1f}pt below).')
            if kind == 'answers':
                if 'howtoapproachthequestion' in compact(content) or (hindi and any((d.get('fill') and d['rect'].width > 400 and (d['rect'].height < 2) and (d['fill'][1] > d['fill'][0] + 0.1) for d in page.get_drawings()))):
                    if not _approach_frame(page):
                        issue('approach_frame', number, 'The approach box needs the reference green 0.96pt border.')
                body_words = [w for w in words if 65 < w[1] < 745]
                if any((w[0] < 40 or w[2] > 572 for w in body_words)):
                    issue('body_width', number, 'Model-answer text crosses its side margins.')
                if any((w[3] > 745 and w[1] < 745 for w in words)):
                    issue('body_footer', number, 'Model-answer content enters the footer clearance.')
                if role.get('role') != 'closing' and (not body_words) and (not any((im['bbox'][1] > 65 and im['bbox'][3] - im['bbox'][1] > 100 for im in images))):
                    issue('empty_body', number, 'Unintended empty model-answer page.')
                spans = _spans(page)
                for s in spans:
                    if 65 < s['bbox'][1] < 745 and s['size'] < rules.LIMITS['min_font'] and (not _script_span(s, spans)):
                        issue('tiny_font', number, 'Body text was shrunk below the reference tolerance.')
                        break
                for code, message in _figure_issues(pdf, i, page, images):
                    issue(code, number, message)
                if any((im['width'] == 693 for im in images)) and (not _body_lines(page)):
                    issue('promo_alone', number, 'The promotion banner has a page to itself (the question index left no room for it).', 'warning')
                if role.get('role') == 'answer' and i + 1 < len(manifest or ()) and (manifest[i + 1].get('role') == 'answer') and (manifest[i + 1].get('question') == role.get('question')):
                    bottoms = [ln[3] for ln in _body_lines(page)] + [im['bbox'][3] for im in _figures(page, images)]
                    if bottoms and max(bottoms) < 420:
                        issue('short_page', number, 'The page ends before half-way while its answer continues overleaf.', 'warning')
                for im in images:
                    endmatter = (im['width'], im['height']) in ((74, 68), (517, 71)) and im['bbox'][1] >= 700 and (im['bbox'][3] <= 766)
                    if not endmatter and im['bbox'][1] > 65 and (im['bbox'][0] < 40 or im['bbox'][2] > 572 or im['bbox'][3] > 746):
                        issue('image_bounds', number, 'A diagram or promotion crosses the content margins.')
                        break
                if role.get('role') in ('index', 'promo') or (not manifest and i == 0):
                    for im in images:
                        if im['width'] == 693 and im['height'] in (432, 538, 582):
                            width = im['bbox'][2] - im['bbox'][0]
                            height = im['bbox'][3] - im['bbox'][1]
                            scale = width / rules.PROMO_WIDTH
                            if not rules.PROMO_MIN_SCALE - 0.01 <= scale <= 1 + 2 / rules.PROMO_WIDTH or not any((abs(height - p['height'] * scale) < 2 for p in rules.PROMOS)):
                                issue('promotion_shape', number, 'The approved promotion has been narrowed or distorted.')
            if kind == 'questions' and (role.get('role') in ('question', 'question_continued', 'writing', 'feedback') or (not manifest and i >= 3)):
                strokes = list(_rules(page))
                for x in (72, 539.5):
                    if not any((k == 'v' and abs(a - x) < 2 and (hi - lo > 600) for k, a, lo, hi in strokes)):
                        issue('writing_margin', number, f'Writing margin at x={x:g} is missing.')
                if role.get('role') == 'writing':
                    extra = [w for w in words if 65 < w[1] < 720]
                    if extra:
                        issue('writing_space', number, 'A blank writing page contains unexpected text.')
                if role.get('role') == 'feedback':
                    for label in rules.FEEDBACK:
                        if compact(label) not in compact(content):
                            issue('feedback_label', number, f'Office-use scoring label is missing: {label}')
                    if any((w[1] < 638 for w in words if w[1] > 65)):
                        issue('feedback_space', number, 'Office-use scoring area consumes the blank writing area.')
                if re.search('^\\s*(Answer:|How to Approach the Question:)', content, re.M | re.I):
                    issue('answer_leak', number, 'Model-answer content leaked into the writing booklet.')
            collisions = 0
            by_top = sorted(words, key=lambda w: w[1])
            for a_index, a in enumerate(by_top):
                for b in by_top[a_index + 1:]:
                    if b[1] > a[3]:
                        break
                    if hindi and abs(a[1] - b[1]) < 1 and (abs(a[3] - b[3]) < 1):
                        continue
                    if hindi and abs(a[1] - b[1]) < 1.5 and (_marks_only(a[4]) or _marks_only(b[4])):
                        continue
                    overlap = fitz.Rect(a[:4]) & fitz.Rect(b[:4])
                    if overlap.width > 2 and overlap.height > 0.65 * min(a[3] - a[1], b[3] - b[1]):
                        if kind == 'questions' and number == 1 and ('FEE' in (a[4], b[4])):
                            issue('reference_cover_artifact', number, 'The supplied cover has a stray FEE run over its index header.', 'warning')
                            continue
                        collisions += 1
            if collisions:
                issue('text_overlap', number, f'{collisions} word overlaps detected.')
            qnumb = _question_number(page, kind)
            if qnumb is not None and (not (kind == 'answers' and role.get('role') in ('index', 'promo'))):
                detected.append((qnumb, i))
            metrics.append({'page': number, 'role': role.get('role'), 'words': len(words), 'images': len(images), 'body_bottom': round(max((w[3] for w in words if w[1] > 65), default=65), 2)})
        if kind == 'questions':
            if not all((label in compact(pdf[0].get_text()) for label in ('name', 'contact', 'regn', 'email', 'index'))):
                issue('student_cover', 1, 'Student details or the evaluator index is missing.')
            if len(pdf) < 2 or 'spaceforfeedback' not in compact(pdf[1].get_text()):
                issue('evaluator_page', 2, 'The overall evaluator feedback page is missing.')
            for pos, (qnumb, first) in enumerate(detected):
                end = detected[pos + 1][1] if pos + 1 < len(detected) else len(pdf)
                last = pdf[end - 1]
                if not all((compact(label) in compact(last.get_text()) for label in rules.FEEDBACK)):
                    issue('last_page_feedback', end, f'Question {qnumb} must end with its office-use scoring box.')
                if hindi:
                    marks = _marks_of(' '.join((pdf[p].get_text() for p in range(first, end))))
                else:
                    m = re.search('(\\d+)\\s*Marks?', pdf[first].get_text(), re.I)
                    marks = int(m[1]) if m else None
                if marks in rules.PAGES_FOR_MARKS and end - first < rules.PAGES_FOR_MARKS[marks]:
                    issue('answer_page_budget', first + 1, f'Question {qnumb} has insufficient writing pages.')
                if marks in rules.PAGES_FOR_MARKS:
                    continuations = sum(('cont.' in pdf[p].get_textbox(fitz.Rect(0, 72, 72, 120)) for p in range(first + 1, end)))
                    if end - first != rules.PAGES_FOR_MARKS[marks] + continuations:
                        issue('answer_page_count', first + 1, f'Question {qnumb}: writing pages do not match marks plus stem continuations.')
        elif pdf.page_count and closing:
            end_images = {(im['width'], im['height']) for im in pdf[-1].get_image_info() if im['bbox'][1] >= 700}
            if not {(74, 68), (517, 71)} <= end_images:
                issue('closing_artwork', len(pdf), 'Closing customer-service/web-app strip is missing.')
            footer_labels = [d for d in pdf[-1].get_drawings() if d.get('fill') is not None and 230 <= d['rect'].x0 <= 300 and (715 <= d['rect'].y0 <= 721) and (d['rect'].width >= 50) and (6 <= d['rect'].height <= 12)]
            if len(footer_labels) < 2:
                issue('closing_link_label', len(pdf), 'Closing Web/App label is missing.')
            if not any((link.get('uri', '').startswith(('https://', 'http://')) and link['from'].y0 >= 700 for link in pdf[-1].get_links())):
                issue('closing_link', len(pdf), 'Closing Web/App hyperlink is missing.')
        if manifest and len(manifest) != len(pdf):
            issue('manifest_length', 0, 'Recorded page plan does not match the finished PDF.')
    return {'file': Path(path).name, 'kind': kind, 'pages': metrics, 'issues': issues, 'question_starts': detected, 'ok': not any((i['severity'] == 'error' for i in issues))}

def _hindi_chars(value):
    return Counter((c for c in value if 'ऀ' <= c <= 'ॿ' or (c.isascii() and c.isalnum())))

def _hindi_expected(fragments, bold=False):
    from .weekly_mains import _story_page, esc
    tag = ('<b>', '</b>') if bold else ('', '')
    doc, _ = _story_page(''.join((f'<p>{tag[0]}{esc(f)}{tag[1]}</p>' for f in fragments)), 500, 60000)
    try:
        return _hindi_chars(doc[0].get_text())
    finally:
        doc.close()
HINDI_LOSS = 0.002

def _hindi_content_issues(result, pdf, first, end, number, fragments, question):
    issues = []

    def issue(code, message):
        issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': code, 'message': f'Question {number}: {message}'})
    if result['kind'] == 'questions':
        actual = ' '.join((pdf[p].get_textbox(fitz.Rect(80, 75, 535, 620)) for p in range(first, end)))
        required = _hindi_expected([question.stem], bold=True)
    else:
        actual = ' '.join((' '.join((b[4] for b in pdf[p].get_text('blocks') if b[1] > 65)) for p in range(first, end)))
        required = _hindi_expected([question.stem], bold=True) + _hindi_expected([f for f, _ in fragments[1:]])
    missing = required - _hindi_chars(actual)
    lost = sum(missing.values())
    if lost > max(2, HINDI_LOSS * sum(required.values())):
        issue('missing_words', f"{lost} of {sum(required.values())} source characters are missing (e.g. {''.join((c for c, _ in missing.most_common(10)))}).")
    latin = [w for f, _ in fragments for w in tokens(f) if w.isascii()]
    if not _ordered_words(' '.join(latin), [w for w in tokens(actual) if w.isascii()]):
        issue('missing_content', 'numbers or English words of the source are missing or reordered.')
    content = ' '.join((pdf[p].get_text() for p in range(first, end))).replace('\xa0', ' ')
    if not any(({int(m[1]), int(m[2])} == {question.words, question.marks} for m in LABEL_NUMBERS.finditer(content))):
        issue('question_metadata', 'words/marks do not match the selected source.')
    return issues
LABEL_NUMBERS = re.compile('\\(\\s*(\\d{1,3})\\s*[^\\d()]{1,15}?,\\s*(\\d{1,3})\\s*[^\\d()]{1,15}?\\)')

def _marks_of(content):
    for m in LABEL_NUMBERS.finditer(content):
        values = [int(m[1]), int(m[2])]
        found = [v for v in values if v in rules.PAGES_FOR_MARKS]
        if len(found) == 1:
            return found[0]
    return None

def check_pair(answers_path, questions_path, sections=None, layout=None, source=None, closing=True, hindi=False):
    layout = layout or {}
    a = check_pdf(answers_path, 'answers', layout.get('answers'), closing=closing, hindi=hindi) if answers_path else None
    q = check_pdf(questions_path, 'questions', layout.get('questions'), hindi=hindi)
    results = [r for r in (a, q) if r is not None]
    issues = [{'file': r['file'], **i} for r in results for i in r['issues']]
    expected = [question for section in sections or [] for question in section.questions]
    if expected:
        for result in results:
            numbers = [n for n, _ in result['question_starts']]
            if numbers != list(range(1, len(expected) + 1)):
                issues.append({'file': result['file'], 'page': 0, 'severity': 'error', 'code': 'question_sequence', 'message': f'Expected questions 1-{len(expected)} once each; found {numbers}.'})
        if all((len(r['question_starts']) == len(expected) for r in results)):
            with fitz.open(answers_path or questions_path) as apdf, fitz.open(questions_path) as qpdf:
                for result, pdf in ((a, apdf), (q, qpdf)):
                    if result is None:
                        continue
                    for i, (number, first) in enumerate(result['question_starts']):
                        end = result['question_starts'][i + 1][1] if i + 1 < len(expected) else len(pdf)
                        actual_text = ' '.join((pdf[p].get_textbox(fitz.Rect(80, 75, 535, 620)) for p in range(first, end))) if result['kind'] == 'questions' else ' '.join((' '.join((b[4] for b in pdf[p].get_text('blocks') if b[1] > 65)) for p in range(first, end)))
                        actual = compact(actual_text)
                        fragments = list(expected_fragments(expected[i], True)) if result['kind'] == 'answers' else [(expected[i].stem, False)]
                        if hindi:
                            issues.extend(_hindi_content_issues(result, pdf, first, end, number, fragments, expected[i]))
                            if result['kind'] == 'answers' and any((b.tag == qn('w:tbl') and APPROACH.match(text(b)) for b in expected[i].blocks)) and (not _approach_frame(pdf[first])):
                                issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'approach_frame', 'message': f'Question {number}: the approach box needs the reference green 0.96pt border.'})
                            if source is not None and result['kind'] == 'answers':
                                if _missing_pictures(_source_pictures(expected[i], source), _pdf_pictures(pdf, first, end)):
                                    issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'missing_picture', 'message': f'Question {number}: a source diagram is missing or changed.'})
                            continue
                        actual_words = tokens(actual_text)
                        required_words = Counter((w for fragment, _ in fragments for w in tokens(fragment) if len(w) <= 30))
                        missing_words = required_words - Counter(actual_words)
                        if missing_words:
                            issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'missing_words', 'message': f'Question {number}: source word occurrences missing: {dict(missing_words.most_common(8))}'})
                        cursor = 0
                        for fragment, is_table in fragments:
                            needle = compact(fragment)
                            found = actual.find(needle, cursor)
                            if found < 0:
                                if is_table and _ordered_words(fragment, actual_words):
                                    continue
                                issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'missing_content', 'message': f'Question {number}: missing or reordered source text: {fragment[:90]}'})
                                break
                            cursor = found + len(needle)
                        if source is not None and result['kind'] == 'answers':
                            if _missing_pictures(_source_pictures(expected[i], source), _pdf_pictures(pdf, first, end)):
                                issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'missing_picture', 'message': f'Question {number}: a source diagram is missing or changed.'})
                        marks = expected[i].marks
                        words = expected[i].words
                        content = ' '.join((pdf[p].get_text() for p in range(first, end))).replace('\xa0', ' ')
                        pattern = f'(?:{words}\\s+Words\\s*,\\s*{marks}\\s+Marks|{marks}\\s+Marks\\s*,\\s*{words}\\s+Words)'
                        if not re.search(pattern, content, re.I):
                            issues.append({'file': result['file'], 'page': first + 1, 'severity': 'error', 'code': 'question_metadata', 'message': f'Question {number}: words/marks do not match the selected source.'})
                total = sum((item.marks for item in expected))
                total_label = f':\\s*{total}\\s+\\S' if hindi else f'Total\\s+Marks:\\s*{total}\\s+Marks'
                if not re.search(total_label, ' '.join((p.get_textbox(fitz.Rect(400, 140, 560, 170)) if hindi else p.get_text() for p in qpdf)), re.I):
                    issues.append({'file': q['file'], 'page': 3, 'severity': 'error', 'code': 'total_marks', 'message': f'The question index must show {total} total marks.'})
    errors = [i for i in issues if i['severity'] == 'error']
    return {'rules_version': rules.VERSION, 'ok': not errors, 'errors': len(errors), 'warnings': sum((i['severity'] == 'warning' for i in issues)), 'issues': issues, 'answers': a, 'questions': q}

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--answers', required=True)
    parser.add_argument('--questions', required=True)
    parser.add_argument('--output')
    args = parser.parse_args()
    report = check_pair(args.answers, args.questions)
    value = json.dumps(report, indent=2, ensure_ascii=False)
    if args.output:
        Path(args.output).write_text(value, encoding='utf-8')
    print(value)
    return 0 if report['ok'] else 1
if __name__ == '__main__':
    raise SystemExit(main())
