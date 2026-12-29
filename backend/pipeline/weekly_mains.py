import contextvars
import copy
import dataclasses
import html
import io
import os
import re
import base64
import json
import shutil
import tempfile
from functools import lru_cache
from pathlib import Path
import fitz
from docx.oxml.ns import qn
from ..weekly_source import ANSWER_LABEL, APPROACH, in_fallback, read_source, run_pictures, select_sections, text, textbox_line
from .. import mac
from . import weekly_rules as rules
ROOT = Path(__file__).resolve().parents[2]
TEMPLATE = ROOT / 'assets' / 'templates' / 'weekly_mains.pdf'
PAGES_FOR_MARKS = rules.PAGES_FOR_MARKS

def esc(s):
    return html.escape(s, quote=True)
NBSP_RUN = re.compile('[^\\s\\u00a0\\u202f]+(?:[\\u00a0\\u202f]+[^\\s\\u00a0\\u202f]+)+')
VIRAMA_JOIN = ('्', '\u200c', '\u200d')

def _break_after(value, i):
    import unicodedata
    return unicodedata.category(value[i])[0] != 'M' and value[i - 1] not in VIRAMA_JOIN

def _chunk(token, size):
    whole = set()
    for m in re.finditer('[A-Za-z0-9]+', token):
        if len(m[0]) <= size:
            whole.update(range(m.start() + 1, m.end()))
    out, last = ([], 0)
    i = size
    while i < len(token):
        while i < len(token) and (i in whole or not _break_after(token, i)):
            i += 1
        if i < len(token):
            out.append(token[last:i])
            last = i
        i += size
    out.append(token[last:])
    return '\u200b'.join(out)

def _wrap_tokens(value, size=24, longest=36):
    value = NBSP_RUN.sub(lambda m: re.sub('[\\u00a0\\u202f]+', ' ', m[0]) if len(m[0]) >= longest else m[0], value)
    return re.sub('\\S{%d,}' % longest, lambda m: _chunk(m[0], size), value)

def _wrap_markup(markup):

    def fix(m):
        return esc(_wrap_tokens(html.unescape(m[0]).replace('\xa0', ' ').replace('\u202f', ' '), 12, 16))
    return re.sub('(?<=>)[^<]+', fix, markup)
STORY_EDGE = 12
STORY_CLIP = re.compile(b'(?<![\\d.\\-])(-?[\\d.]+) (-?[\\d.]+) (-?[\\d.]+) (-?[\\d.]+) re\\s+W\\*?\\s+n')

def _open_story_clips(doc, rect):
    r = fitz.Rect(rect)

    def widen(m):
        x, y, w, h = (float(v) for v in m.groups())
        if abs(x - r.x0) < 0.02 and abs(w - r.width) < 0.02:
            return b'%.3f %s %.3f %s re\nW n' % (x - STORY_EDGE, m[2], w + 2 * STORY_EDGE, m[4])
        return m[0]
    for page in doc:
        for xref in page.get_contents():
            data = doc.xref_stream(xref)
            new = STORY_CLIP.sub(widen, data) if data else data
            if new != data:
                doc.update_stream(xref, new)

def _overflow(doc, x0, x1, slack=0.6):
    return [w for p in doc for w in p.get_text('words') if w[4].strip() and (w[0] < x0 - slack or w[2] > x1 + slack)]
_HINDI = contextvars.ContextVar('weekly_hindi', default=False)

def _hindi():
    return _HINDI.get()
HINDI_CA = re.compile('समसामयिकी|समसामयिक\\s*मुद्दे|कर[ें]{1,2}ट\\s*अफेयर्स')

def _name_key(subject):
    key = re.sub('\\s*&\\s*|\\s+and\\s+', ' and ', subject.lower())
    return re.sub('\\s+', ' ', re.sub('[^a-z0-9 ]+', ' ', key)).strip()

def hindi_subject(subject):
    import difflib
    names = rules.HINDI_SUBJECTS

    def one(key):
        for tail in rules.HINDI_SUBJECT_TAILS:
            if key.endswith(' ' + tail):
                key = key[:-len(tail) - 1]
        if key in names:
            return names[key]
        close = difflib.get_close_matches(key, names, n=1, cutoff=0.84)
        return names[close[0]] if close else None
    key = _name_key(subject)
    if not key:
        return None
    found = one(key)
    if found:
        return found
    parts = [p.strip() for p in re.split('\\band\\b|,', key) if p.strip()]
    hindi = [one(p) for p in parts]
    if len(parts) > 1 and all(hindi):
        return rules.title_for(hindi, hindi=True)
    return None

def _subject_name(section):
    subject = section.subject
    if not _hindi() or re.search('[ऀ-ॿ]', subject):
        return subject
    hindi = hindi_subject(subject)
    if hindi == rules.HINDI_SUBJECTS['current affairs']:
        own = HINDI_CA.search(section.label or '')
        if own:
            return own[0]
    return hindi or subject

def _hindi_fonts():
    cache = Path(tempfile.gettempdir()) / 'docpilot_weekly_fonts'
    wanted = {'NirmalaUI.ttf': ('Nirmala UI', 'Nirmala.ttf'), 'NirmalaUI-Bold.ttf': ('Nirmala UI Bold', 'NirmalaB.ttf')}
    if all(((cache / name).is_file() for name in wanted)):
        return cache
    cache.mkdir(parents=True, exist_ok=True)
    collection = Path(mac.font_file('Nirmala.ttc'))
    missing = ValueError('The Hindi weekly format needs the Windows Nirmala UI font (regular and bold).')
    if collection.is_file():
        from fontTools.ttLib import TTCollection
        faces = {f['name'].getDebugName(4): f for f in TTCollection(str(collection)).fonts}
        for name, (full, _) in wanted.items():
            if full not in faces:
                raise missing
            part = cache / f'{name}.{os.getpid()}.tmp'
            faces[full].save(str(part))
            os.replace(part, cache / name)
    else:
        for name, (_, single) in wanted.items():
            single = Path(mac.font_file(single))
            if not single.is_file():
                raise missing
            shutil.copyfile(single, cache / name)
    return cache

def _css():
    if _hindi():
        fonts = _hindi_fonts()
        faces = ''.join((f'@font-face {{font-family: Weekly; font-weight:{weight}; font-style:{style}; src:url({name});}}' for weight, style, name in [('normal', 'normal', 'NirmalaUI.ttf'), ('bold', 'normal', 'NirmalaUI-Bold.ttf'), ('normal', 'italic', 'NirmalaUI.ttf'), ('bold', 'italic', 'NirmalaUI-Bold.ttf')]))
        return (faces + rules.HINDI_STYLES, fonts)
    names = [('normal', 'normal', 'times.ttf'), ('bold', 'normal', 'timesbd.ttf'), ('normal', 'italic', 'timesi.ttf'), ('bold', 'italic', 'timesbi.ttf')]
    fonts = Path(mac.font_folder([name for _, _, name in names]))
    if not all(((fonts / name).is_file() for _, _, name in names)):
        raise ValueError('The weekly format requires the Windows Times New Roman fonts.')
    faces = ''.join((f'@font-face {{font-family: Weekly; font-weight:{weight}; font-style:{style}; src:url({name});}}' for weight, style, name in names))
    return (faces + rules.STYLES, fonts)
FIGURE_TAG = re.compile('<p class="figure" style="([^"]*)"><img style="width:([\\d.]+)pt;height:([\\d.]+)pt" src="data:image/png;base64,([A-Za-z0-9+/=]{44})')

def _break_before_shrunk_figure(markup, rendered, top_rect):
    import base64
    figures = []
    for m in FIGURE_TAG.finditer(markup):
        head = base64.b64decode(m[4])
        figures.append((m, (int.from_bytes(head[16:20], 'big'), int.from_bytes(head[20:24], 'big')), float(m[2])))
    if not figures:
        return None
    sizes = {f[1] for f in figures}
    k = 0
    for page in rendered:
        for im in sorted(page.get_image_info(), key=lambda im: im['bbox'][1]):
            if (im['width'], im['height']) not in sizes or k >= len(figures):
                continue
            m, _, wanted = figures[k]
            if im['bbox'][2] - im['bbox'][0] < wanted - 1.5 and 'page-break-before' not in m[1] and (im['bbox'][1] > fitz.Rect(top_rect).y0 + 30):
                return markup[:m.start(1)] + 'page-break-before:always;' + markup[m.start(1):]
            k += 1
    return None
KEEP_TABLE = '<table class="keep">'

def _table_at(markup, start):
    depth = 0
    for m in re.finditer('<(/?)table\\b[^>]*>', markup[start:]):
        depth += -1 if m[1] else 1
        if depth == 0:
            return markup[start:start + m.end()]
    return markup[start:]

def _keep_split_table(markup, starts, rect, continuation):
    for key, (page, top) in sorted(starts.items(), key=lambda kv: kv[1]):
        box = fitz.Rect(continuation if page > 1 and continuation else rect)
        tag = f'<table class="keep" id="{key}">'
        at = markup.find(tag)
        if at < 0:
            continue
        height = _html_height(_table_at(markup, at), box.width)
        if top + height > box.y1 - 1 and height < fitz.Rect(continuation or rect).height - 4:
            return markup.replace(tag, f'<p style="page-break-before:always;margin:0"></p><table class="keep" id="{key}" data-moved="1">', 1)
    return None

def render_html(markup, rect, cancelled=lambda: False, continuation_rect=None, _hard=False):
    css, fonts = _css()
    count = iter(range(1, 10 ** 6))
    markup = re.sub(re.escape(KEEP_TABLE), lambda m: f'<table class="keep" id="keep{next(count)}">', markup)
    story = fitz.Story(html=markup, user_css=css, archive=fitz.Archive(str(fonts)))
    buf = io.BytesIO()
    writer = fitz.DocumentWriter(buf)
    more, count, overflow, kept = (True, 0, False, {})

    def where(pos):
        if pos.id and pos.id.startswith('keep') and (pos.id not in kept):
            kept[pos.id] = (pos.page, pos.rect[1])
    try:
        while more:
            if cancelled():
                raise InterruptedError('stopped')
            count += 1
            if count > rules.LIMITS['max_pages']:
                raise ValueError('Weekly content could not fit. Check for an oversized table or image.')
            device = writer.begin_page(fitz.Rect(0, 0, 612, 792))
            more, filled = story.place(fitz.Rect(continuation_rect if count > 1 and continuation_rect else rect))
            if KEEP_TABLE[:-1] in markup:
                story.element_positions(where, {'page': count})
            overflow = overflow or fitz.Rect(filled).y1 > 792
            story.draw(device)
            writer.end_page()
    finally:
        writer.close()
    grouped = re.compile('<table class="heading-group"><tr><td>(.*?)</td></tr></table>', re.S)
    if overflow and grouped.search(markup):
        return render_html(grouped.sub('\\1', markup), rect, cancelled, continuation_rect, _hard)
    result = fitz.open(stream=buf.getvalue(), filetype='pdf')
    for box in {tuple(rect), tuple(continuation_rect or rect)}:
        _open_story_clips(result, box)
    left = min(fitz.Rect(rect).x0, fitz.Rect(continuation_rect or rect).x0)
    right = max(fitz.Rect(rect).x1, fitz.Rect(continuation_rect or rect).x1)
    if not _hard and _overflow(result, left, right):
        result.close()
        return render_html(_wrap_markup(markup), rect, cancelled, continuation_rect, True)
    moved = _keep_split_table(markup, kept, rect, continuation_rect)
    if moved is not None:
        result.close()
        return render_html(moved, rect, cancelled, continuation_rect, _hard)
    moved = _break_before_shrunk_figure(markup, result, continuation_rect or rect)
    if moved is not None:
        result.close()
        return render_html(moved, rect, cancelled, continuation_rect, _hard)
    if len(result) > 2 and any((not p.get_text().strip() and (not p.get_image_info()) for p in result)):
        result.close()
        raise ValueError('A table row or image cannot fit the weekly content area. Split the oversized row or reduce the image in the source.')
    return result
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
WP_ANCHOR = WP + 'anchor'
FIGURE_WIDTH = 200
ANSWER_WIDTH = 527.02 - 22.58
WRAP_MAX = 0.6 * ANSWER_WIDTH
WRAP_GAP = 12

def _wrap_side(anchor, width):
    if anchor is None or width > WRAP_MAX or (not any((anchor.find(WP + tag) is not None for tag in ('wrapSquare', 'wrapTight', 'wrapThrough')))):
        return 'center'
    pos = anchor.find(WP + 'positionH')
    align = pos.find(WP + 'align') if pos is not None else None
    if align is not None and align.text in ('left', 'right'):
        return align.text
    offset = pos.find(WP + 'posOffset') if pos is not None else None
    if offset is not None and offset.text:
        left = int(offset.text) / 12700
        if pos.get('relativeFrom') == 'page':
            left -= 72
        return 'right' if left + width / 2 > ANSWER_WIDTH / 2 else 'left'
    return 'right'

def _run_html(el, source, plain_bold=False, pictures=None, every_picture=False):
    result = []
    drawing_run, caption = (None, None)
    for r in el.iter(qn('w:r')):
        if in_fallback(r):
            continue
        rp = r.find(qn('w:rPr'))
        if rp is not None and any((x.get(qn('w:val')) == 'red' for x in rp.findall(qn('w:highlight')))):
            continue
        t = ''.join((esc(_wrap_tokens(x.text or '')) if x.tag == qn('w:t') else '<br/>' if x.tag == qn('w:br') else ' ' if x.tag == qn('w:tab') else '' for x in r))
        if rp is not None:
            for tag, html_tag in [('b', 'b'), ('i', 'i'), ('u', 'u')]:
                if tag == 'b' and plain_bold:
                    continue
                prop = rp.find(qn('w:' + tag))
                if prop is not None and prop.get(qn('w:val')) not in ('0', 'false', 'none'):
                    t = f'<{html_tag}>{t}</{html_tag}>'
            vert = rp.find(qn('w:vertAlign'))
            if vert is not None and vert.get(qn('w:val')) in ('subscript', 'superscript'):
                tag = 'sub' if vert.get(qn('w:val')) == 'subscript' else 'sup'
                t = f'<{tag}>{t}</{tag}>'
        if caption is not None and textbox_line(r) and any((a is drawing_run for a in r.iterancestors())):
            caption.append('<br/>' + t)
            continue
        result.append('<br/>' + t if textbox_line(r) else t)
        for blip in run_pictures(r):
            rid = blip.get(qn('r:embed')) or blip.get(qn('r:id'))
            if not rid or rid not in source.doc.part.rels:
                raise ValueError('A source diagram has a missing image relationship.')
            if source.doc.part.rels[rid].is_external:
                raise ValueError('A diagram is linked to an external file. Embed it in the DOCX before formatting.')
            blob = source.doc.part.rels[rid].target_part.blob
            import base64
            try:
                pix = fitz.Pixmap(blob)
            except Exception:
                raise ValueError('A source diagram uses an unsupported image format. Embed it as PNG or JPEG before formatting.')
            if pix.colorspace is not None and pix.colorspace.n not in (1, 3):
                pix = fitz.Pixmap(fitz.csRGB, pix)
            data = base64.b64encode(pix.tobytes('png')).decode()
            extent = next(r.iter('{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent'), None)
            width = int(extent.get('cx')) / 12700 if extent is not None else pix.width * 0.75
            height = int(extent.get('cy')) / 12700 if extent is not None else pix.height * 0.75
            factor = min(1, 498 / max(width, 1), 570 / max(height, 1))
            img = f'<img style="width:{width * factor}pt;height:{height * factor}pt" src="data:image/png;base64,{data}"/>'
            drawing = any((a.tag.endswith('}Choice') for a in blip.iterancestors()))
            anchor = next((a for a in blip.iterancestors() if a.tag == WP_ANCHOR), None)
            if pictures is not None and drawing and (width * factor >= FIGURE_WIDTH):
                drawing_run, caption = (r, [])
                pictures.append((img, width * factor, height * factor, 'center', caption))
                continue
            if pictures is not None and (not drawing) and (every_picture or anchor is not None or width * factor >= FIGURE_WIDTH):
                pictures.append((img, width * factor, height * factor, _wrap_side(anchor, width * factor), []))
                continue
            if drawing:
                result.append('<br/>')
            result.append(img)
    return ''.join(result)
INLINE_ANSWER = re.compile('\\s*(?:ans(?:wer)?|उत्तर)\\s*:\\s*(?=\\S)', re.I)
APPROACH_POINT = re.compile('^(Introduction|Body|Conclusion|भूमिका|मुख्य\\s*भाग|निष्कर्ष)\\s*:', re.I)

def _answer_label():
    return rules.HINDI['answer_label'] if _hindi() else 'Answer:'

def _cut_head(el, head):
    el = copy.deepcopy(el)
    blank = lambda c: c.isspace() or c == '\u200b'
    n = sum((1 for c in head if not blank(c)))
    for t in el.iter(qn('w:t')):
        value = t.text or ''
        k = 0
        while k < len(value) and (n > 0 or blank(value[k])):
            n -= not blank(value[k])
            k += 1
        t.text = value[k:]
        if k < len(value):
            break
    for node in list(el.iter(qn('w:t'), qn('w:br'), qn('w:cr'))):
        if node.tag == qn('w:t'):
            if (node.text or '').strip():
                break
        else:
            node.getparent().remove(node)
    return el

def block_html(el, source):
    if el.tag == qn('w:p') and el.find('./' + qn('w:pPr') + '/' + qn('w:numPr')) is None:
        m = INLINE_ANSWER.match(text(el))
        if m:
            return f'<p class="answer-label"><b>{_answer_label()}</b></p>' + block_html(_cut_head(el, m.group(0)), source)
    if el.tag == qn('w:tbl'):
        if APPROACH.match(text(el)):
            paras = [p for p in el.iter(qn('w:p')) if text(p)]
            content, in_body = ([], False)
            for i, p in enumerate(paras):
                if not text(p):
                    continue
                if i == 0:
                    heading = rules.HINDI['approach_heading'] if _hindi() else rules.APPROACH['heading']
                    content.append(f'<h3>{heading}</h3>')
                else:
                    t = text(p)
                    num = p.find('./' + qn('w:pPr') + '/' + qn('w:numPr'))
                    point = APPROACH_POINT.match(t)
                    if point:
                        marker, nested = ('❖', False)
                        in_body = bool(re.match('(?i)body|मुख्य', point[1]))
                    elif _hindi() and in_body:
                        marker, nested = ('➢', True)
                        if num is not None:
                            _list_marker(num, source)
                    elif num is not None:
                        marker, nested = _list_marker(num, source)
                    else:
                        marker, nested = ('❖', False)
                    content.append(_bullet_html(_run_html(p, source), marker, nested, approach=True))
            return '<div class="approach">' + ''.join(content) + '</div>'
        rows, active = ([], {})
        for tr in el.findall(qn('w:tr')):
            cells, column, continued = ([], 0, set())
            for tc in tr.findall(qn('w:tc')):
                span = tc.find('./' + qn('w:tcPr') + '/' + qn('w:gridSpan'))
                colspan = int(span.get(qn('w:val'))) if span is not None else 1
                merge = tc.find('./' + qn('w:tcPr') + '/' + qn('w:vMerge'))
                if merge is not None and merge.get(qn('w:val')) != 'restart':
                    if column not in active or text(tc):
                        raise ValueError('A vertical table merge has missing or hidden content. Repair that merged cell in the source.')
                    cell = active[column]
                    if id(cell) not in continued:
                        cell['rowspan'] += 1
                        continued.add(id(cell))
                else:
                    cell = {'colspan': colspan, 'rowspan': 1, 'html': ''.join((block_html(b, source) for b in tc if b.tag in (qn('w:p'), qn('w:tbl'))))}
                    cells.append(cell)
                    for c in range(column, column + colspan):
                        if merge is not None:
                            active[c] = cell
                        else:
                            active.pop(c, None)
                column += colspan
            rows.append(cells)
        grid = el.find(qn('w:tblGrid'))
        columns = len(grid) if grid is not None else max((sum((c['colspan'] for c in row)) for row in rows))
        flowing = []
        for row in rows:
            chunks = [_cell_chunks(c['html'], 498 * c['colspan'] / max(columns, 1) - 10) for c in row]
            count = max((len(c) for c in chunks), default=1)
            if count > 1 and any((c['rowspan'] > 1 for c in row)):
                raise ValueError('An oversized vertically merged table cell cannot fit at the house font. Split that merged cell into smaller rows in the source.')
            for i in range(count):
                flowing.append('<tr>' + ''.join((f'''<td colspan="{cell['colspan']}" rowspan="{cell['rowspan']}">{(parts[i] if i < len(parts) else '')}</td>''' for cell, parts in zip(row, chunks))) + '</tr>')
        keep = any((c['rowspan'] > 1 for row in rows for c in row))
        return ('<table class="keep">' if keep else '<table>') + ''.join(flowing) + '</table>'
    value = text(el)
    real_runs = [r for r in el.iter(qn('w:r')) if any((t.text and t.text.strip() for t in r.iter(qn('w:t'))))]
    if next(el.iter(qn('w:txbxContent')), None) is not None:
        real_runs = [r for r in real_runs if not in_fallback(r) and (not any((a.tag == qn('w:txbxContent') for a in r.iterancestors()))) and any((t.text and t.text.strip() for t in r.findall(qn('w:t'))))]
        value = ''.join((t.text or '' for r in real_runs for t in r.findall(qn('w:t'))))
    bold_chars = sum((len(''.join((t.text or '' for t in r.iter(qn('w:t'))))) for r in real_runs if (b := r.find('./' + qn('w:rPr') + '/' + qn('w:b'))) is not None and b.get(qn('w:val')) not in ('0', 'false')))
    plain_bold = len(value) > 140 and bold_chars / max(len(value), 1) >= 0.8
    pictures = []
    content = _run_html(el, source, plain_bold=plain_bold, pictures=pictures, every_picture=not text(el).strip())
    figures = ''.join((f"""<p class="figure" style="text-align:center;margin:4pt 0 6pt">{img}{''.join(cap)}</p>""" if side == 'center' else f"<!--wrap {side} {w:.2f} {h:.2f}-->{img}{''.join(cap)}<!--/wrap-->" for img, w, h, side, cap in pictures))
    if not text(el) and '<img ' not in content:
        return figures
    return _paragraph_html(el, source, content) + figures

def _paragraph_html(el, source, content):
    num = el.find('./' + qn('w:pPr') + '/' + qn('w:numPr'))
    if num is not None:
        marker, nested = _list_marker(num, source)
        return _bullet_html(content, marker, nested)
    if text(el).lower() == _answer_label().lower():
        return '<p class="answer-label">' + (content if '<b>' in content else f'<b>{content}</b>') + '</p>'
    if ANSWER_LABEL.fullmatch(text(el)):
        return f'<p class="answer-label"><b>{_answer_label()}</b></p>'
    runs = [r for r in el.iter(qn('w:r')) if any((t.text and t.text.strip() for t in r.iter(qn('w:t'))))]
    bold_heading = runs and all(((b := r.find('./' + qn('w:rPr') + '/' + qn('w:b'))) is not None and b.get(qn('w:val')) not in ('0', 'false') for r in runs))
    if len(text(el)) <= 110 and (bold_heading or text(el).lower() in ('introduction', 'body', 'conclusion') or (_hindi() and text(el).rstrip(' :') in ('भूमिका', 'मुख्य भाग', 'निष्कर्ष'))):
        return '<p class="body-heading">' + content + '</p>'
    return '<p>' + content + '</p>'

def _bullet_html(content, marker, nested, approach=False):
    if marker in ('❖', '➢'):
        glyph_width = 7.91 if marker == '➢' else 8.88
        indent = (18 if nested or _hindi() else 22.56) if approach else 18
        data = _bullet_image('arrow' if marker == '➢' else 'diamond')
        label = f'<img style="width:{glyph_width}pt;height:10.99pt;vertical-align:-2.04pt" src="data:image/png;base64,{data}"/><span style="font-size:{indent - glyph_width}pt">\u2003</span>'
    else:
        label = esc(marker) + ' &nbsp;'
    return f'''<p class="{('nested' if nested else 'bullet')}">{label}{content}</p>'''

def _html_height(markup, width):
    css, fonts = _css()
    story = fitz.Story(html='<div class="answer-content" style="margin:0">' + markup + '</div>', user_css=css, archive=fitz.Archive(str(fonts)))
    more, filled = story.place(fitz.Rect(0, 0, max(width, 30), 50000))
    return 50000 if more else fitz.Rect(filled).y1

def _slice_element(element, start, end):
    from lxml import etree
    cursor = 0

    def piece(value):
        nonlocal cursor
        value = value or ''
        before = cursor
        cursor += len(value)
        return value[max(0, start - before):max(0, min(len(value), end - before))]

    def walk(node):
        clone = etree.Element(node.tag, attrib=dict(node.attrib))
        clone.text = piece(node.text)
        for child in node:
            position = cursor
            copied = walk(child)
            copied.tail = piece(child.tail)
            if child.tag not in ('img', 'br') or start <= position < end:
                clone.append(copied)
        return clone
    out = walk(element)
    if start:
        style = out.get('style', '').strip(';')
        out.set('style', (style + ';' if style else '') + 'text-indent:0')
    return etree.tostring(out, encoding='unicode', method='html')

def _cell_chunks(markup, width):
    if _html_height(markup, width) <= 490:
        return [markup]
    from lxml import html as lhtml, etree
    root = lhtml.fragment_fromstring(markup, create_parent='div')
    chunks, current = ([], '')

    def append(value):
        nonlocal current
        if current and _html_height(current + value, width) > 490:
            chunks.append(current)
            current = ''
        current += value
    for node in root:
        value = etree.tostring(node, encoding='unicode', method='html')
        if _html_height(value, width) <= 490:
            append(value)
            continue
        if node.tag == 'table':
            for row in node.xpath('./tr|./tbody/tr|./thead/tr'):
                append('<table>' + etree.tostring(row, encoding='unicode', method='html') + '</table>')
            continue
        visible = ''.join(node.itertext())
        ends = [m.end() for m in re.finditer('\\S+\\s*', visible)]
        if not ends:
            raise ValueError('A table picture is too tall. Reduce its height to fit one page.')
        offset = 0
        while offset < len(visible):
            options = [end for end in ends if end > offset]
            lo, hi, best = (0, len(options) - 1, None)
            while lo <= hi:
                mid = (lo + hi) // 2
                candidate = _slice_element(node, offset, options[mid])
                if _html_height(candidate, width) <= 490:
                    best = options[mid]
                    lo = mid + 1
                else:
                    hi = mid - 1
            if best is None:
                raise ValueError('A table cell has a word or picture taller than one page. Split it in the source.')
            append(_slice_element(node, offset, best))
            if best < len(visible):
                chunks.append(current)
                current = ''
            offset = best
    if current:
        chunks.append(current)
    return chunks or [markup]

@lru_cache(maxsize=2)
def _bullet_image(name):
    return base64.b64encode((TEMPLATE.parent / f'weekly_{name}.png').read_bytes()).decode()
WRAP_MARK = re.compile('<!--wrap (\\w+) ([\\d.]+) ([\\d.]+)-->(.*?)<!--/wrap-->', re.S)

def _wrap_figures(parts):
    out, i = ([], 0)
    while i < len(parts):
        marks = list(WRAP_MARK.finditer(parts[i]))
        if not marks:
            out.append(parts[i])
            i += 1
            continue
        side, width, height, img = (marks[0][1], float(marks[0][2]), float(marks[0][3]), marks[0][4])
        extra = ''.join((f'<p class="figure" style="text-align:center;margin:4pt 0 6pt">{m[4]}</p>' for m in marks[1:]))
        own = WRAP_MARK.sub('', parts[i])
        column = ANSWER_WIDTH - width - WRAP_GAP
        side_text, j = ([own] if re.sub('<[^>]+>', '', own).strip() else [], i + 1)
        while j < len(parts) and _html_height(''.join(side_text), column + 22.58) < height - 6:
            nxt = parts[j]
            if nxt.startswith(('<div class="approach"', '<table', '<p class="answer-label"')) or WRAP_MARK.search(nxt):
                break
            side_text.append(nxt)
            j += 1
        if not side_text:
            out.append(f'<p class="figure" style="text-align:center;margin:4pt 0 6pt">{img}</p>' + extra)
            i += 1
            continue
        text_cell = f"""<td style="width:{column:.2f}pt">{''.join(side_text)}</td>"""
        picture_cell = f'<td style="width:{width + WRAP_GAP:.2f}pt;text-align:{side}">{img}</td>'
        cells = text_cell + picture_cell if side == 'right' else picture_cell + text_cell
        out.append(f'<table class="wrap"><tr>{cells}</tr></table>' + extra)
        i = j
    return out

def _answer_html(blocks, source):
    parts = [value for b in blocks if (value := block_html(b, source))]
    answer_index = next((i for i, p in enumerate(parts) if 'class="answer-label"' in p), None)
    if answer_index is None:
        insertion = 1 if parts and parts[0].startswith('<div class="approach">') else 0
        if insertion < len(parts) and re.fullmatch('<p[^>]*>(?:<b>)?(?:Introduction|भूमिका)\\s*:?(?:</b>)?</p>', parts[insertion], re.I):
            parts.pop(insertion)
        parts.insert(insertion, f'<p class="answer-label"><b>{_answer_label()}</b></p>')
    parts = _wrap_figures(parts)
    result, i = ([], 0)
    while i < len(parts):
        if parts[i].startswith('<p class="body-heading">') and i + 1 < len(parts) and parts[i + 1].startswith('<p') and (len(re.sub('<[^>]+>', '', parts[i + 1])) < rules.LIMITS['max_heading_group_chars']):
            result.append('<table class="heading-group"><tr><td>' + parts[i] + parts[i + 1] + '</td></tr></table>')
            i += 2
        else:
            result.append(parts[i])
            i += 1
    return ''.join(result)

def _list_marker(num, source):

    def value(el, tag, default='0'):
        child = el.find(qn('w:' + tag))
        return child.get(qn('w:val'), default) if child is not None else default
    nid, level = (value(num, 'numId'), int(value(num, 'ilvl')))
    numbering = source.doc.part.numbering_part.element
    numdef = next((n for n in numbering.findall(qn('w:num')) if n.get(qn('w:numId')) == nid), None)
    if numdef is None:
        raise ValueError('A source list is missing its numbering definition.')
    abstract_id = value(numdef, 'abstractNumId')
    abstract = next((n for n in numbering.findall(qn('w:abstractNum')) if n.get(qn('w:abstractNumId')) == abstract_id), None)
    lvl = next((n for n in abstract.findall(qn('w:lvl')) if n.get(qn('w:ilvl')) == str(level)), None) if abstract is not None else None
    if lvl is None:
        raise ValueError('A source list level is missing its definition.')
    if not hasattr(source, '_list_levels'):
        source._list_levels, source._list_counts = ({}, {})
        for n in source.doc.element.body.iter(qn('w:numPr')):
            key, lev = (value(n, 'numId'), int(value(n, 'ilvl')))
            source._list_levels[key] = min(source._list_levels.get(key, lev), lev)
    nested = level > source._list_levels.get(nid, level)
    fmt = value(lvl, 'numFmt', 'bullet')
    if fmt == 'bullet':
        return ('➢' if nested else '❖', nested)
    if fmt == 'none':
        return ('', nested)
    if fmt not in ('decimal', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman'):
        raise ValueError(f'Unsupported weekly list format: {fmt}.')
    start = int(value(lvl, 'start', '1'))
    override = next((n for n in numdef.findall(qn('w:lvlOverride')) if n.get(qn('w:ilvl')) == str(level)), None)
    if override is not None:
        start = int(value(override, 'startOverride', str(start)))
    key = (nid, level)
    source._list_counts[key] = source._list_counts.get(key, start - 1) + 1
    for k in list(source._list_counts):
        if k[0] == nid and k[1] > level:
            del source._list_counts[k]

    def formatted(number):
        if fmt == 'decimal':
            return str(number)
        if fmt.lower().endswith('letter'):
            label = ''
            while number:
                number, digit = divmod(number - 1, 26)
                label = chr(97 + digit) + label
        else:
            label = ''
            for n, roman in [(1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'), (100, 'c'), (90, 'xc'), (50, 'l'), (40, 'xl'), (10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')]:
                while number >= n:
                    label += roman
                    number -= n
        return label.upper() if fmt.startswith('upper') else label
    pattern = value(lvl, 'lvlText', '%' + str(level + 1) + '.')
    return (re.sub('%(\\d)', lambda m: formatted(source._list_counts.get((nid, int(m[1]) - 1), 1)), pattern), nested)
HEADROOM = 10

def _story_page(markup, width, height=4000):
    css, fonts = _css()
    height += HEADROOM
    story = fitz.Story(html=f'<div style="padding-top:{HEADROOM}pt">{markup}</div>', user_css=css, archive=fitz.Archive(str(fonts)))
    buf = io.BytesIO()
    writer = fitz.DocumentWriter(buf)
    device = writer.begin_page(fitz.Rect(0, 0, width + STORY_EDGE, height))
    more, _ = story.place(fitz.Rect(0, 0, width, height))
    story.draw(device)
    writer.end_page()
    writer.close()
    if more:
        raise ValueError('A question is too long for one weekly page. Shorten its text in the source.')
    doc = fitz.open('pdf', buf.getvalue())
    _open_story_clips(doc, (0, 0, width, height))
    rows = []
    for block in doc[0].get_text('dict')['blocks']:
        for line in block.get('lines', ()):
            for span in line['spans']:
                if not span['text'].strip():
                    continue
                base = span['origin'][1]
                row = next((r for r in rows if abs(r[4] - base) < 1.5), None)
                box = span['bbox']
                if row is None:
                    rows.append([box[0], box[1], box[2], box[3], base])
                else:
                    row[0], row[1] = (min(row[0], box[0]), min(row[1], box[1]))
                    row[2], row[3] = (max(row[2], box[2]), max(row[3], box[3]))
    return (doc, [tuple(r) for r in sorted(rows, key=lambda r: r[4])])

def _hline_doc(value, size, bold):
    style = f'margin:0;text-align:left;font-size:{size}pt;line-height:{size * 1.6:.2f}pt' + (';font-weight:bold' if bold else '')
    return _story_page(f'<p style="{style}">{esc(value)}</p>', 1200, size * 4)

@lru_cache(maxsize=256)
def _hwidth(value, size=rules.HINDI['size'], bold=True):
    doc, lines = _hline_doc(value, size, bold)
    doc.close()
    return max((r[2] for r in lines), default=0)

@lru_cache(maxsize=64)
def _hink(value, size=rules.HINDI['size'], bold=True):
    doc, lines = _hline_doc(value, size, bold)
    try:
        if not lines:
            return (0, 0)
        dpi = 288
        pm = doc[0].get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
        rows = [y for y in range(pm.height) if min(pm.samples[y * pm.width:(y + 1) * pm.width]) < 128]
        base = lines[0][4]
        return (base - rows[0] * 72 / dpi, (rows[-1] + 1) * 72 / dpi - base)
    finally:
        doc.close()

@lru_cache(maxsize=64)
def _eink(value, size, name='cambriab.ttf'):
    with fitz.open() as doc:
        page = doc.new_page(width=1200, height=size * 4)
        base = size * 2
        _put_text(page, (10, base), value, _font(name), size)
        dpi = 288
        pm = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
        rows = [y for y in range(pm.height) if min(pm.samples[y * pm.width:(y + 1) * pm.width]) < 128]
        if not rows:
            return (0, 0)
        return (base - rows[0] * 72 / dpi, (rows[-1] + 1) * 72 / dpi - base)

def _hline(page, value, x, baseline, size=rules.HINDI['size'], bold=True, align='left'):
    doc, lines = _hline_doc(value, size, bold)
    try:
        if not lines:
            return 0
        width, base = (max((r[2] for r in lines)), lines[0][4])
        start = x if align == 'left' else x - width / 2 if align == 'center' else x - width
        clip = fitz.Rect(0, 0, min(1200, width + size), doc[0].rect.height)
        page.show_pdf_page(fitz.Rect(start, baseline - base, start + clip.width, baseline - base + clip.height), doc, 0, clip=clip)
        return width
    finally:
        doc.close()

class _HQuestion:

    def __init__(self, q, text_left, right, leading, label_right):
        self.width, self.leading, self.text_left = (right - text_left, leading, text_left)
        markup = f'<p style="margin:0;font-weight:bold;text-align:justify;line-height:{leading}pt">{esc(_wrap_tokens(q.stem))}</p>'
        self.doc, self.lines = _story_page(markup, self.width)
        if any((r[2] > self.width + 0.6 for r in self.lines)):
            self.doc.close()
            self.doc, self.lines = _story_page(_wrap_markup(markup), self.width)
        if not self.lines:
            raise ValueError('A question has no text that can be printed.')
        self.label = rules.HINDI['label'].format(words=q.words, marks=q.marks)
        self.label_right = label_right
        self.label_x = label_right - _hwidth(self.label)
        self.share = text_left + self.lines[-1][2] + 8 <= self.label_x

    def paste(self, page, first, last, baseline):
        top = 0 if first == 0 else self.lines[first][4] - 0.72 * self.leading
        bottom = self.doc[0].rect.height if last == len(self.lines) else self.lines[last - 1][4] + 0.28 * self.leading
        clip = fitz.Rect(0, top, self.width + 4, bottom)
        shift = baseline - self.lines[first][4]
        page.show_pdf_page(fitz.Rect(self.text_left, top + shift, self.text_left + clip.width, bottom + shift), self.doc, 0, clip=clip)

    def close(self):
        self.doc.close()

def _hquestion_block(page, q, number, left, text_left, right, baseline, leading, label_gap, label_right):
    block = _HQuestion(q, text_left, right, leading, label_right)
    try:
        _hline(page, f'{number}.', left, baseline)
        block.paste(page, 0, len(block.lines), baseline)
        label_y = baseline + (len(block.lines) - 1) * leading + (0 if block.share else label_gap)
        _hline(page, block.label, label_right, label_y, align='right')
        return label_y
    finally:
        block.close()

def _hquestion_height(q, text_left, right, leading, label_gap, label_right):
    block = _HQuestion(q, text_left, right, leading, label_right)
    try:
        return (len(block.lines) - 1) * leading + (0 if block.share else label_gap)
    finally:
        block.close()

def question_html(q, number, writing=False):
    label = f'({q.marks} Marks, {q.words} Words)' if writing else f'({q.words} Words, {q.marks} Marks)'
    if _hindi():
        label = rules.HINDI['label'].format(words=q.words, marks=q.marks)
    prefix = '' if writing else f'{number}. &nbsp; '
    return f"""<p class="question{(' writing' if writing else '')}">{prefix}{esc(_wrap_tokens(q.stem))}</p><p class="metadata">{label}</p>"""

def _stamp_number(page, n, answers=False, offline=False):
    if answers:
        rect, fill, x, y = (fitz.Rect(540, 29.5, 612, 42), (0, 0, 0) if offline else (0.663, 0.82, 0.557), 547, 40)
    else:
        rect, fill, x, y = (fitz.Rect(565, 30.5, 612, 46), (0, 0, 0), 572, 42)
    page.draw_rect(rect, color=None, fill=fill)
    page.insert_text((x, y), str(n), fontname='tiro', fontsize=11, color=(1, 1, 1))

def _append_rendered(out, rendered, furniture, background, answers=False, first_overlay=None, close_rendered=True):
    try:
        for p in rendered:
            dest = out.new_page(width=612, height=792)
            dest.show_pdf_page(dest.rect, furniture, background)
            if p.number == 0 and first_overlay is not None:
                dest.show_pdf_page(dest.rect, first_overlay, 0)
            dest.show_pdf_page(dest.rect, rendered, p.number)
    finally:
        if close_rendered:
            rendered.close()

def _hindi_header(page, series, date):
    h = rules.HINDI
    if series:
        size = next((s for s in (20.04, 18, 16, 14) if _hwidth(series, s) <= 524), None)
        if size is None:
            raise ValueError('The series title is too long. Use a shorter series/batch title.')
        _hline(page, series, 306, h['series_baseline'], size, align='center')
    for y in h['rules']:
        page.draw_line((47.2, y), (565.5, y), color=h['rule_color'], width=h['rule_width'])
    _hline(page, h['page1_title'], 304, h['title_baseline'], 20.04, align='center')
    box = fitz.Rect(h['date_box'])
    page.draw_rect(box, color=(0, 0, 0), fill=(1, 1, 1), width=0.75)
    font = _font()
    _put_text(page, ((box.x0 + box.x1) / 2 - font.text_length(date, fontsize=h['date_size']) / 2, h['date_baseline']), date, font, h['date_size'])
OFFLINE_RULE = (0.267, 0.447, 0.769)
OFFLINE_CODE_BOX = fitz.Rect(470, 82.7, 557, 122.8)

def _offline_header(page, title, code, cambria):
    for y in (78.5, 127.1):
        page.draw_line((44, y), (568, y), color=OFFLINE_RULE, width=0.96)
    hindi = _hindi()
    length = (lambda t, fontsize: _hwidth(t, fontsize)) if hindi else cambria.text_length
    label = rules.HINDI['page1_title'] if hindi else 'Weekly Mains Question'
    words = title.split()
    halves = sorted(([' '.join(words[:k]), ' '.join(words[k:])] for k in range(1, len(words))), key=lambda pair: max((length(x, fontsize=12) for x in pair)))
    options = [([title], size) for size in (15.93, 15, 14, 13, 12, 11)] + [(halves[0], size) for size in (13, 12, 11, 10) if halves]
    for subject_lines, size in options:
        lines = subject_lines + [label]
        widest = max((length(t, fontsize=size) for t in lines))
        if widest <= 2 * (OFFLINE_CODE_BOX.x0 - 8 - 306):
            centre = 306
            break
        if widest <= OFFLINE_CODE_BOX.x0 - 8 - 46:
            centre = (46 + OFFLINE_CODE_BOX.x0 - 8) / 2
            break
    else:
        raise ValueError('Too many subjects for the offline title. Create smaller subject combinations.')
    if hindi:
        pitch = 18.9 * size / 15.93
        inks = [_hink(t, size) for t in lines]
        block = inks[0][0] + pitch * (len(lines) - 1) + inks[-1][1]
        first = (78.5 + 127.1) / 2 - block / 2 + inks[0][0]
        baselines = [first + i * pitch for i in range(len(lines))]
    elif len(lines) == 2 and size == 15.93:
        baselines = (97.3, 116.2)
    else:
        pitch = 18.9 * size / 15.93 if len(lines) == 2 else size * 1.18
        inks = [_eink(t, size) for t in lines]
        block = inks[0][0] + pitch * (len(lines) - 1) + inks[-1][1]
        first = (78.5 + 127.1) / 2 - block / 2 + inks[0][0]
        baselines = [first + i * pitch for i in range(len(lines))]
    for text_line, baseline in zip(lines, baselines):
        if hindi:
            _hline(page, text_line, centre, baseline, size, align='center')
            continue
        _put_text(page, (centre - cambria.text_length(text_line, fontsize=size) / 2, baseline), text_line, cambria, size)
    page.draw_rect(OFFLINE_CODE_BOX, color=(0, 0, 0), fill=(1, 1, 1), width=0.72)
    if not _fit_text(page, OFFLINE_CODE_BOX + (4, 3, -4, -3), code, sizes=(14, 13, 12, 11, 10, 9, 8)):
        raise ValueError('The test code does not fit its box. Use a shorter code, like WT ETH & CA 02.')

def _fit_text(page, rect, value, sizes=(11, 10, 9, 8, 7)):
    font, words = (_font(), value.split())
    for size in sizes:
        lead = size * 1.15
        width = lambda line: font.text_length(line, fontsize=size)
        options = [[value]] + sorted(([' '.join(words[:k]), ' '.join(words[k:])] for k in range(1, len(words))), key=lambda pair: max((width(x) for x in pair)))
        for lines in options:
            if len(lines) * lead <= rect.height + 0.5 and all((width(x) <= rect.width for x in lines)):
                top = rect.y0 + (rect.height - len(lines) * lead) / 2
                for i, line in enumerate(lines):
                    _put_text(page, (rect.x0 + (rect.width - width(line)) / 2, top + i * lead + size * 0.89), line, font, size)
                return True
    return False

def _hindi_band_lines(page, title, cover, x0, y0, x1):
    room = 2 * min(306 - (x0 + 8), x1 - 82 - 8 - 306)
    top = rules.COVER['band'][1] if cover else y0
    first, second = (22.9, 47.2) if cover else (21.5, 48.5)
    for size in (15.96, 15, 14):
        sizes = (size, size) if cover else (min(size, 15), size)
        if _hwidth(title, sizes[0]) <= room and _hwidth(rules.HINDI['band_title'], sizes[1]) <= room:
            _hline(page, title, 306, top + first, sizes[0], align='center')
            _hline(page, rules.HINDI['band_title'], 306, top + second, sizes[1], align='center')
            return True
    return False

def _band(page, title, date, cover=False):
    x0, y0, x1, y1 = (39, 124, 573, 180) if cover else (72, 74, 543, 132)
    fill_rect = fitz.Rect(rules.COVER['band']) if cover else fitz.Rect(x0, y0, x1, y1)
    page.draw_rect(fill_rect, color=None, fill=rules.COVER['blue'])
    box = fitz.Rect(x0 + 8, y0 + 6, x1 - 89, y1 - 6)
    header = f'<p style="font-weight:bold;text-align:center;font-size:14pt">{esc(title.upper())}<br/>WEEKLY MAINS TEST</p>'
    hindi_centred = _hindi() and _hindi_band_lines(page, title, cover, x0, y0, x1)
    for size in (15.96, 14, 12, 10) if _hindi() else (14, 12, 10):
        if hindi_centred:
            break
        if _hindi():
            first = size if cover else min(size, 15)
            markup = f"""<div style="font-weight:bold;line-height:{size * 1.2:.2f}pt;padding-top:{HEADROOM}pt"><p style="text-align:center;margin:0 0 {(3.5 if cover else 5)}pt;font-size:{first}pt">{esc(title)}</p><p style="text-align:center;margin:0;font-size:{size}pt">{esc(rules.HINDI['band_title'])}</p></div>"""
        elif cover:
            markup = f"""<div style="font-weight:bold;font-size:{size}pt;line-height:{size + 0.52}pt"><p style="text-align:center;margin:0 0 {rules.COVER['title_gap']}pt">{esc(title.upper())}</p><p style="text-align:center;margin:0">WEEKLY MAINS TEST</p></div>"""
        else:
            markup = header.replace('font-size:14pt', f'font-size:{size}pt')
        rendered = render_html(markup, box + (0, -HEADROOM, 0, 0) if _hindi() else box)
        if len(rendered) == 1:
            page.show_pdf_page(page.rect, rendered, 0)
            rendered.close()
            break
        rendered.close()
    else:
        if not hindi_centred:
            raise ValueError('Too many subjects for the weekly title band. Create smaller subject combinations.')
    pill = fitz.Rect(x1 - 82, y0 + 20, x1 - 8, y0 + 43)
    page.draw_rect(pill, color=(0.3, 0.3, 0.3), fill=(0.859, 0.898, 0.945), width=0.7)
    if not _fit_text(page, pill + (2, 2, -2, -1), date):
        raise ValueError('The test date / code does not fit its box. Use a shorter code, like WT 02.')
    if cover:
        page.draw_rect(fitz.Rect(rules.COVER['outline']), color=(0, 0, 0), fill=None, width=rules.COVER['outline_width'])

def _index_html(sections, answers):
    result, n = ([], 0)
    for s in sections:
        result.append(f'<h3>{esc(_subject_name(s))}</h3>')
        for q in s.questions:
            n += 1
            result.append(question_html(q, n))
    return ''.join(result)

def _font(name='timesbd.ttf'):
    return fitz.Font(fontfile=mac.font_file(name))

def _put_text(page, origin, value, font=None, size=rules.TYPE['body_pdf']):
    writer = fitz.TextWriter(page.rect)
    writer.append(origin, value, font=font or _font(), fontsize=size)
    writer.write_text(page)

def _question_layout(q, number, left, text_left, right, baseline, leading=13.92, metadata_gap=16.92):
    font = _font()
    lines, line = ([], '')
    split_words = []
    for word in q.stem.split():
        while font.text_length(word, fontsize=rules.TYPE['body_pdf']) > right - text_left:
            end = max(1, int(len(word) * (right - text_left) / font.text_length(word, fontsize=rules.TYPE['body_pdf'])))
            while end > 1 and font.text_length(word[:end], fontsize=rules.TYPE['body_pdf']) > right - text_left:
                end -= 1
            split_words.append(word[:end])
            word = word[end:]
        if word:
            split_words.append(word)
    for word in split_words:
        candidate = (line + ' ' + word).strip()
        if line and font.text_length(candidate, fontsize=rules.TYPE['body_pdf']) > right - text_left + 2:
            lines.append(line)
            line = word
        else:
            line = candidate
    if line:
        lines.append(line)
    label = f'({q.words} Words, {q.marks} Marks)'
    label_right = right - 2.76
    label_x = label_right - font.text_length(label, fontsize=rules.TYPE['body_pdf'])
    last_y = baseline + (len(lines) - 1) * leading
    same_line = font.text_length(lines[-1], fontsize=rules.TYPE['body_pdf']) + 8 <= label_x - text_left
    label_y = last_y if same_line else last_y + metadata_gap
    return (lines, label, label_x, label_y)

def _draw_line(page, line, x, right, baseline, justify=False):
    font = _font()
    words = line.split()
    if justify and len(words) > 1:
        gap = (right - x - sum((font.text_length(w, fontsize=rules.TYPE['body_pdf']) for w in words))) / (len(words) - 1)
        for word in words:
            _put_text(page, (x, baseline), word, font)
            x += font.text_length(word, fontsize=rules.TYPE['body_pdf']) + gap
    else:
        _put_text(page, (x, baseline), line, font)

def _flow_index(sections, furniture, cancelled, writing=False, title='', date='', total=0):
    out = fitz.open()
    left, text_left, right = (72, 94.3, 543) if writing else (42.48, 69.5, 567.34)
    first_y, leading = (171.14, 15.8) if writing else (148.94, 13.92)
    bottom, qnumber = (rules.MODEL['bottom'], 0)

    def new_page():
        if len(out) >= rules.LIMITS['max_pages']:
            raise ValueError('The weekly question index exceeds the supported page limit.')
        p = out.new_page(width=612, height=792)
        if writing:
            p.show_pdf_page(fitz.Rect(73, 0, 538, 70), furniture, 2, clip=fitz.Rect(73, 0, 538, 70))
            _band(p, title, date)
            value = f'Total Marks: {total} Marks'
            _put_text(p, (543 - _font().text_length(value, fontsize=rules.TYPE['body_pdf']), 154.54), value)
        else:
            p.show_pdf_page(p.rect, furniture, 4)
        return (p, first_y)
    p, y = new_page()
    last_bottom = first_y
    for section in sections:
        show_subject = True
        for q in section.questions:
            qnumber += 1
            if cancelled():
                out.close()
                raise InterruptedError('stopped')
            if show_subject:
                if y + 16.92 + leading * 2 > bottom:
                    p, y = new_page()
                _put_text(p, (left, y), section.subject)
                y += 16.92
                show_subject = False
            lines, label, label_x, _ = _question_layout(q, qnumber, left, text_left, right, y, leading)
            share = _font().text_length(lines[-1], fontsize=rules.TYPE['body_pdf']) + 8 <= label_x - text_left
            needed = (len(lines) - 1) * leading + (0 if share else 16.92) + 2.38
            if y + needed > bottom and needed < bottom - first_y - 16.92:
                p, y = new_page()
                _put_text(p, (left, y), section.subject)
                y += 16.92
            for i, line in enumerate(lines):
                required = 2.38 + (16.92 if i == len(lines) - 1 and (not share) else 0)
                if y + required > bottom:
                    p, y = new_page()
                    _put_text(p, (left, y), section.subject)
                    y += 16.92
                    _put_text(p, (left, y), '...')
                if i == 0:
                    _put_text(p, (left, y), f'{qnumber}.')
                _draw_line(p, line, text_left, right, y, i < len(lines) - 1)
                if i < len(lines) - 1:
                    y += leading
            if not share:
                y += 16.92
            _put_text(p, (label_x, y), label)
            last_bottom = y + 2.38
            y += 24.84
    return (out, last_bottom)

def _flow_index_hindi(sections, furniture, cancelled, writing=False, title='', date='', total=0):
    g = rules.HINDI['writing_index' if writing else 'answers_index']
    out = fitz.open()
    bottom, qnumber, leading = (rules.MODEL['bottom'], 0, g['leading'])

    def new_page():
        if len(out) >= rules.LIMITS['max_pages']:
            raise ValueError('The weekly question index exceeds the supported page limit.')
        p = out.new_page(width=612, height=792)
        if writing:
            p.show_pdf_page(fitz.Rect(73, 0, 538, 70), furniture, 2, clip=fitz.Rect(73, 0, 538, 70))
            _band(p, title, date)
            _hline(p, rules.HINDI['total'].format(total=total), g['right'], rules.HINDI['total_baseline'], align='right')
        else:
            p.show_pdf_page(p.rect, furniture, 4)
        return (p, g['first'])
    p, y = new_page()
    label_y = y
    for section in sections:
        show_subject = True
        name = _subject_name(section)
        for q in section.questions:
            qnumber += 1
            if cancelled():
                out.close()
                raise InterruptedError('stopped')
            block = _HQuestion(q, g['text_left'], g['right'], leading, g['right'])
            try:
                count = len(block.lines)
                needed = (count - 1) * leading + (0 if block.share else g['label_gap']) + 5
                if show_subject:
                    if y + g['subject_gap'] + min(needed, 2 * leading) > bottom:
                        p, y = new_page()
                    _hline(p, name, g['left'], y)
                    y += g['subject_gap']
                    show_subject = False
                if y + needed > bottom and needed < bottom - g['first'] - g['subject_gap']:
                    p, y = new_page()
                    _hline(p, name, g['left'], y)
                    y += g['subject_gap']
                _hline(p, f'{qnumber}.', g['left'], y)
                first = 0
                while first < count:
                    room = int((bottom - 5 - y) // leading) + 1
                    last = min(count, first + max(1, room))
                    block.paste(p, first, last, y)
                    y += (last - first - 1) * leading
                    first = last
                    if first < count:
                        p, y = new_page()
                        _hline(p, name, g['left'], y)
                        y += g['subject_gap']
                        _hline(p, '...', g['left'], y)
                if not block.share:
                    y += g['label_gap']
                    if y + 5 > bottom:
                        p, y = new_page()
                        _hline(p, name, g['left'], y)
                        y += g['subject_gap']
                _hline(p, block.label, g['right'], y, align='right')
                label_y = y
                y += g['gap']
            finally:
                block.close()
    return (out, label_y + rules.HINDI['promo_gap'] - 2.13)

def _append_promo(answers, furniture, last_bottom, sections, layout, notes):
    available = 743.6 - (last_bottom + 2.13)
    count = sum((len(s.questions) for s in sections))
    preferred = 'compact' if count >= 5 else 'tall' if sections[0].subject == 'Science & Technology' else 'standard'
    choices = sorted(rules.PROMOS, key=lambda item: (item['name'] != preferred, -item['height']))
    chosen = next((item for item in choices if item['height'] <= available), None)
    scale = 1.0
    compact = next((item for item in rules.PROMOS if item['name'] == 'compact'))
    if not chosen and available >= compact['height'] * rules.PROMO_MIN_SCALE:
        chosen, scale = (compact, available / compact['height'])
    if chosen:
        page = answers[-1]
        top = last_bottom + 2.13
    else:
        chosen = next((item for item in rules.PROMOS if item['name'] == preferred))
        page = answers.new_page(width=612, height=792)
        page.show_pdf_page(page.rect, furniture, 4)
        layout.append({'role': 'promo'})
        top = 150
        notes.append('Cover promotion moved to its own page to keep the full-width artwork clear of the question index.')
    asset = TEMPLATE.parent / f"weekly_promo_{chosen['name']}.png"
    width, height = (rules.PROMO_WIDTH * scale, chosen['height'] * scale)
    left = 42.5 + (rules.PROMO_WIDTH - width) / 2
    page.insert_image(fitz.Rect(left, top, left + width, top + height), filename=str(asset), keep_proportion=False)

def _score_index(writing, furniture, questions, title, date, layout):
    for first in range(10, len(questions), 20):
        p = writing.new_page(width=612, height=792)
        p.show_pdf_page(fitz.Rect(73, 0, 538, 70), furniture, 2, clip=fitz.Rect(73, 0, 538, 70))
        _band(p, title, date)
        _put_text(p, (72, 158), 'Evaluator index (continued)')
        x = (72, 175, 325, 539)
        for i, label in enumerate(('Question number', 'Maximum marks', 'Marks obtained')):
            _put_text(p, (x[i] + 5, 181), label)
        bottom = 218 + len(questions[first:first + 20]) * 23
        for column in x:
            p.draw_line((column, 166), (column, bottom), width=0.5)
        for y in [166, 190] + [218 + r * 23 for r in range(len(questions[first:first + 20]) + 1)]:
            p.draw_line((72, y), (539, y), width=0.5)
        layout.append({'role': 'score_index'})

def _draw_question(page, q, number, left, text_left, right, baseline, leading=13.92, metadata_gap=16.92):
    lines, label, label_x, label_y = _question_layout(q, number, left, text_left, right, baseline, leading, metadata_gap)
    font = _font()
    _put_text(page, (left, baseline), f'{number}.', font)
    for i, line in enumerate(lines):
        y = baseline + i * leading
        if i < len(lines) - 1 and ' ' in line:
            words = line.split()
            gap = (right - text_left - sum((font.text_length(w, fontsize=rules.TYPE['body_pdf']) for w in words))) / (len(words) - 1)
            x = text_left
            for word in words:
                _put_text(page, (x, y), word, font)
                x += font.text_length(word, fontsize=rules.TYPE['body_pdf']) + gap
        else:
            _put_text(page, (text_left, y), line, font)
    _put_text(page, (label_x, label_y), label, font)
    return label_y + 2.38

def _model_answer(answers, furniture, source, question, number, layout, cancelled):
    markup = '<div class="answer-content">' + _answer_html(question.blocks, source) + '</div>'
    with fitz.open() as header:
        hp = header.new_page(width=612, height=792)
        if _hindi():
            g = rules.HINDI['question']
            args = (g['text_left'], g['right'], g['leading'], g['label_gap'], g['right'])
            planned = g['baseline'] + _hquestion_height(question, *args) + 10.44
        else:
            planned = _question_layout(question, number, 42.48, 63.74, 569.5, 77.28, metadata_gap=16.82)[3] + 2.38
        if planned < 580:
            if _hindi():
                bottom = _hquestion_block(hp, question, number, g['left'], g['text_left'], g['right'], g['baseline'], g['leading'], g['label_gap'], g['right']) + 10.44
            else:
                bottom = _draw_question(hp, question, number, 42.48, 63.74, 569.5, 77.28, metadata_gap=16.82)
            before = len(answers)
            _append_rendered(answers, render_html(markup, (42.48, bottom + 3.26, 569.5, 738), cancelled, continuation_rect=(42.48, 67, 569.5, 738)), furniture, 3, True, first_overlay=header)
        else:
            long_header = render_html(question_html(question, number), (42.48, 67, 569.5, 738), cancelled)
            try:
                last_bottom = max((b[3] for b in long_header[-1].get_text('blocks')), default=67)
                before = len(answers)
                if last_bottom < 580:
                    if len(long_header) > 1:
                        with fitz.open() as preceding:
                            preceding.insert_pdf(long_header, from_page=0, to_page=len(long_header) - 2)
                            _append_rendered(answers, preceding, furniture, 3, True, close_rendered=False)
                    with fitz.open() as last:
                        last.insert_pdf(long_header, from_page=len(long_header) - 1, to_page=len(long_header) - 1)
                        _append_rendered(answers, render_html(markup, (42.48, last_bottom + 4, 569.5, 738), cancelled, continuation_rect=(42.48, 67, 569.5, 738)), furniture, 3, True, first_overlay=last)
                else:
                    with fitz.open() as copy_header:
                        copy_header.insert_pdf(long_header)
                        _append_rendered(answers, copy_header, furniture, 3, True, close_rendered=False)
                    _append_rendered(answers, render_html(markup, (42.48, 67, 569.5, 738), cancelled), furniture, 3, True)
            finally:
                long_header.close()
        layout.extend(({'role': 'answer', 'question': number} for _ in range(len(answers) - before)))

def _writing_question(question, cancelled):
    result = fitz.open()
    p = result.new_page(width=612, height=792)
    if _hindi():
        g = rules.HINDI['writing']
        args = (g['text_left'], g['right'], g['leading'], g['leading'], g['right'])
        if g['baseline'] + _hquestion_height(question, *args) + 4 <= rules.WRITING['question_bottom']:
            block = _HQuestion(question, *args[:3], g['right'])
            try:
                block.paste(p, 0, len(block.lines), g['baseline'])
                label_y = g['baseline'] + (len(block.lines) - 1) * g['leading'] + (0 if block.share else g['leading'])
                _hline(p, block.label, g['right'], label_y, align='right')
            finally:
                block.close()
            return result
        result.close()
        return render_html(question_html(question, 1, writing=True), (82.5, 83, 531, 600), cancelled)
    lines, _, _, bottom = _question_layout(question, 1, 82.5, 82.5, 531, 92.94, rules.TYPE['leading'], rules.TYPE['leading'])
    if bottom + 2.38 <= rules.WRITING['question_bottom']:
        for i, line in enumerate(lines):
            _draw_line(p, line, 82.5, 531, 92.94 + i * rules.TYPE['leading'], i < len(lines) - 1)
        label = f'({question.marks} Marks, {question.words} Words)'
        _put_text(p, (531 - _font().text_length(label, fontsize=rules.TYPE['body_pdf']), bottom), label)
        return result
    result.close()
    return render_html(question_html(question, 1, writing=True), (82.5, 83, 531, 600), cancelled)

def process(input_path, workdir, variant='English', progress=lambda s, p: None, cancelled=lambda: False, details=None, section_ids=None, **kwargs):
    token = _HINDI.set('Hindi' in variant)
    try:
        return _process(input_path, workdir, variant, progress, cancelled, details, section_ids)
    finally:
        _HINDI.reset(token)

def series_on_pdf(name, hindi):
    if not hindi:
        return (name.upper(), None)
    word, _, year = name.rpartition(' ')
    word = word or name
    hindi_word = rules.HINDI_SERIES.get(word.lower())
    if hindi_word:
        return (f'{hindi_word} {year}'.strip(), None)
    return (name, f'"{word}" has no Hindi spelling in DocPilot yet, so the {name} PDFs print it in English. Send the Hindi spelling to have it added.')

def _process(input_path, workdir, variant, progress, cancelled, details, section_ids):
    import zipfile
    details = dict(details or {})
    picked = details.pop('series_list', None) or []
    if not picked:
        return _build(input_path, workdir, variant, progress, cancelled, details, section_ids)
    hindi = _hindi()
    same = variant.startswith('Offline') or bool(details.get('questions_only'))
    builds, notes = ([], [])
    runs = [(None, details)] if same else [(name, dict(details, series=series_on_pdf(name, hindi)[0])) for name in picked]
    for k, (name, run_details) in enumerate(runs):

        def step(stage, pct, k=k, name=name):
            progress(f'{name}: {stage}' if name else stage, int((k + pct / 100) / len(runs) * 95))
        sub = os.path.join(workdir, f'series_{k + 1}')
        out, run_notes = _build(input_path, sub, variant, step, cancelled, run_details, section_ids)
        builds.append((name, out))
        for n in run_notes:
            if n not in notes:
                notes.append(n)
        note = name and series_on_pdf(name, hindi)[1]
        if note:
            notes.append(note)
    if cancelled():
        raise InterruptedError('stopped')
    progress('Packing the test series ZIP', 97)
    base = os.path.basename(builds[0][1])
    for suffix in ('_Answers.pdf', '_Questions.pdf'):
        base = base.removesuffix(suffix)
    zip_path = os.path.join(workdir, base + '_Series.zip')
    reports = {}
    staged = zip_path + '.part'
    with zipfile.ZipFile(staged, 'w', zipfile.ZIP_DEFLATED) as z:
        for folder in picked:
            built = next((out for name, out in builds if name in (folder, None)))
            stem = built.removesuffix('_Answers.pdf').removesuffix('_Questions.pdf')
            for kind in ('_Answers.pdf', '_Questions.pdf'):
                if os.path.isfile(stem + kind):
                    z.write(stem + kind, f'{folder}/{os.path.basename(stem + kind)}')
            reports[folder] = json.loads(Path(stem + '_FormatCheck.json').read_text(encoding='utf-8'))
    os.replace(staged, zip_path)
    Path(os.path.join(workdir, base + '_FormatCheck.json')).write_text(json.dumps({'ok': all((r['ok'] for r in reports.values())), 'series': reports}, ensure_ascii=False, indent=2), encoding='utf-8')
    for k in range(len(runs)):
        shutil.rmtree(os.path.join(workdir, f'series_{k + 1}'), ignore_errors=True)
    notes.insert(0, f"ZIP with {len(picked)} test series folder{('s' if len(picked) != 1 else '')}: " + ', '.join(picked) + '.')
    progress('Weekly format check passed', 100)
    return (zip_path, notes)

def _build(input_path, workdir, variant, progress, cancelled, details, section_ids):
    from datetime import datetime
    from .weekly_check import check_pair
    hindi = _hindi()
    details = details or {}
    questions_only = bool(details.get('questions_only'))
    source = read_source(input_path, answers=not questions_only)
    sections = select_sections(source, section_ids)
    if questions_only:
        sections = [dataclasses.replace(s, questions=sorted(s.questions, key=lambda q: q.marks)) for s in sections]
    offline = variant.startswith('Offline')
    if offline:
        date = re.sub('\\s+', ' ', details.get('code', '')).strip()
        if not date:
            raise ValueError('Enter the test code (for example WT ETH & CA 02).')
        if len(date) > 40:
            raise ValueError('The test code is too long. Keep it under 40 characters.')
        if re.search('[ऀ-ॿ]', date):
            raise ValueError('Type the test code in English letters (for example WT ECO & POL 02).')
        series = ''
    else:
        raw_date = details.get('date', source.date).strip()
        try:
            date = datetime.strptime(raw_date.replace('/', '-').replace('.', '-'), '%d-%m-%Y').strftime('%d-%m-%Y')
        except ValueError:
            raise ValueError('Enter a valid weekly test date as DD-MM-YYYY.')
        series = details.get('series', source.series).strip()
    questions = [q for s in sections for q in s.questions]
    stems = ' '.join((q.stem for q in questions))
    deva = len(re.findall('[ऀ-ॿ]', stems))
    latin = len(re.findall('[A-Za-z]', stems))
    if deva + latin >= 20:
        if not hindi and deva > latin:
            raise ValueError('This document is in Hindi. Choose a "Weekly Mains Test Hindi" category for it.')
        if hindi and deva < 0.2 * (deva + latin):
            raise ValueError('This document is in English. Choose an English "Weekly Mains Test" category for it.')
    if len(questions) > rules.LIMITS['max_questions']:
        raise ValueError('This weekly test exceeds 200 questions. Split it into separate tests.')
    if any((q.marks not in PAGES_FOR_MARKS for q in questions)):
        raise ValueError('The supplied weekly references support 10- and 15-mark questions only.')
    if not TEMPLATE.is_file():
        raise ValueError('Weekly templates are missing. Build them from the complete Sankalp reference directory.')
    with fitz.open(TEMPLATE) as t:
        if len(t) < 8:
            raise ValueError('Weekly template variants are missing. Run tools/make_weekly_templates.py with the extracted Sankalp ZIP directory.')
    os.makedirs(workdir, exist_ok=True)
    title = rules.title_for([_subject_name(s) for s in sections], hindi)
    room = 250 - len(os.path.abspath(workdir)) - len('/weekly_build_xxxxxxxx/') - len(f'Weekly Test {date}_') - len('_FormatCheck.failed.json')
    safe_title = re.sub('[<>:"/\\\\|?*]', '_', ' & '.join((s.subject for s in sections)))[:max(30, min(100, room))].strip()
    stem = 'Weekly Test ' + re.sub('[<>:"/\\\\|?*]', '_', date) + f'_{safe_title}' + ('_Hindi' if hindi else '')
    names = [stem + '_Answers.pdf', stem + '_Questions.pdf', stem + '_FormatCheck.json']
    notes, layout = ([], {'answers': [], 'questions': []})
    if hindi:
        for s in sections:
            if _subject_name(s) == s.subject and (not re.search('[ऀ-ॿ]', s.subject)):
                notes.append(f'"{s.subject}" has no Hindi name in DocPilot yet, so it is printed in English. Send the Hindi name to have it added.')
    for s in sections:
        if s.equations:
            shown = '; '.join((e[:80] for e in s.equations[:5])) + ('; …' if len(s.equations) > 5 else '')
            notes.append(f"{s.subject}: {len(s.equations)} equation{('s' if len(s.equations) != 1 else '')} printed on one line. Check against the doc: {shown}")
    with tempfile.TemporaryDirectory(prefix='weekly_build_', dir=workdir) as stage:
        paths = [os.path.join(stage, name) for name in names]
        with fitz.open(TEMPLATE) as furniture, fitz.open() as answers, fitz.open() as writing:
            if not questions_only:
                progress('Laying out the weekly question index', 20)
                index, index_bottom = (_flow_index_hindi if hindi else _flow_index)(sections, furniture, cancelled)
                index_pages = len(index)
                answers.insert_pdf(index)
                index.close()
                layout['answers'].extend(({'role': 'index'} for _ in range(index_pages)))
                for i in range(index_pages):
                    page = answers[i]
                    cambria = _font('cambriab.ttf')
                    if offline:
                        _offline_header(page, title, date, cambria)
                        continue
                    if hindi:
                        _hindi_header(page, series, date)
                        continue
                    size = next((size for size in (20.04, 18, 16, 14) if cambria.text_length(series, fontsize=size) <= 524), None)
                    if size is None:
                        raise ValueError('The series title is too long. Use a shorter series/batch title.')
                    _put_text(page, (306 - cambria.text_length(series, fontsize=size) / 2, 90.02), series, cambria, size)
                    for y in (97, 131):
                        page.draw_line((44, y), (568, y), color=(0.55, 0.65, 0.8), width=0.5)
                    label = 'Weekly Mains Questions'
                    _put_text(page, (306 - cambria.text_length(label, fontsize=18) / 2, 119.66), label, cambria, 18)
                    page.draw_rect(fitz.Rect(469, 101, 557, 126), color=(0, 0, 0), width=0.5)
                    date_font = _font()
                    _put_text(page, (513.6 - date_font.text_length(date, fontsize=14.04) / 2, 118.7), date, date_font, 14.04)
                _append_promo(answers, furniture, index_bottom, sections, layout['answers'], notes)
                for n, question in enumerate(questions, 1):
                    progress(f'Formatting model answer {n} of {len(questions)}', 25 + int(35 * n / len(questions)))
                    _model_answer(answers, furniture, source, question, n, layout['answers'], cancelled)
                last = answers[-1]
                last_bottom = max((b[3] for b in last.get_text('blocks') if b[1] > 65), default=67)
                if last_bottom > (725 if offline else 685):
                    last = answers.new_page(width=612, height=792)
                    last.show_pdf_page(last.rect, furniture, 3)
                    layout['answers'].append({'role': 'closing'})
                    last_bottom = 67
                    notes.append('Closing artwork placed on a separate page to preserve the answer and footer clearance.')
                for x in (288, 298, 308, 318):
                    last.draw_circle((x, last_bottom + 12), 2.5, color=(0, 0, 0), width=0.5)
                if not offline:
                    last.show_pdf_page(last.rect, furniture, 7)
                    for link in furniture[7].get_links():
                        if link.get('uri'):
                            last.insert_link({'kind': fitz.LINK_URI, 'from': link['from'], 'uri': link['uri']})
            progress('Building student and evaluator pages', 65)
            writing.insert_pdf(furniture, from_page=0, to_page=1)
            layout['questions'].extend([{'role': 'cover'}, {'role': 'evaluator'}])
            _band(writing[0], title, date, cover=True)
            total = sum((q.marks for q in questions))
            _score_index(writing, furniture, questions, title, date, layout['questions'])
            listing, _ = (_flow_index_hindi if hindi else _flow_index)(sections, furniture, cancelled, writing=True, title=title, date=date, total=total)
            count = len(listing)
            writing.insert_pdf(listing)
            listing.close()
            layout['questions'].extend(({'role': 'index'} for _ in range(count)))
            for n, question in enumerate(questions, 1):
                progress(f'Adding writing pages for question {n}', 70 + int(15 * n / len(questions)))
                rendered = _writing_question(question, cancelled)
                try:
                    for i in range(len(rendered)):
                        writing.insert_pdf(furniture, from_page=2, to_page=2)
                        dest = writing[-1]
                        dest.show_pdf_page(dest.rect, rendered, i)
                        dest.draw_rect(fitz.Rect(9, 81, 68, 104), color=(0, 0, 0), width=0.7)
                        label = f'Que. {n}'
                        x = 38.5 - fitz.get_text_length(label, fontname='tibo', fontsize=11) / 2
                        dest.insert_text((x, 96), label, fontname='tibo', fontsize=11)
                        if i:
                            dest.insert_text((24, 116), 'cont.', fontname='tiro', fontsize=10)
                        layout['questions'].append({'role': 'question' if i == 0 else 'question_continued', 'question': n})
                    for i in range(PAGES_FOR_MARKS[question.marks] - 1):
                        if cancelled():
                            raise InterruptedError('stopped')
                        final = i == PAGES_FOR_MARKS[question.marks] - 2
                        writing.insert_pdf(furniture, from_page=6 if final else 2, to_page=6 if final else 2)
                        layout['questions'].append({'role': 'feedback' if final else 'writing', 'question': n})
                finally:
                    rendered.close()
            for doc, is_answer in ((answers, True), (writing, False)):
                for i, page in enumerate(doc):
                    _stamp_number(page, i + 1, is_answer, offline)
            if cancelled():
                raise InterruptedError('stopped')
            if not questions_only:
                answers.save(paths[0], garbage=4, deflate=True)
            writing.save(paths[1], garbage=4, deflate=True)
        progress('Checking finished weekly PDFs against the formatting rules', 90)
        report = check_pair(None if questions_only else paths[0], paths[1], sections=sections, layout=layout, source=source, closing=not offline, hindi=hindi)
        report['selection'] = [{'subject': s.subject, 'teacher': s.teacher, 'section_id': s.id} for s in sections]
        report['total_marks'] = total
        report['layout'] = layout
        report['questions_only'] = questions_only
        Path(paths[2]).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
        if not report['ok']:
            shutil_report = os.path.join(workdir, stem + '_FormatCheck.failed.json')
            Path(shutil_report).write_bytes(Path(paths[2]).read_bytes())
            summary = '; '.join((f"{i['code']} (page {i['page']}): {i['message']}" for i in report['issues'] if i['severity'] == 'error'))
            raise ValueError('Weekly format check failed: ' + summary[:650])
        for w in report['issues']:
            if w['severity'] == 'warning':
                kind = 'model answers' if w['file'] == names[0] else 'writing booklet'
                notes.append(f"Check page {w['page']} of the {kind}: {w['message']}")
        if cancelled():
            raise InterruptedError('stopped')
        for path, name in zip(paths, names):
            if questions_only and name == names[0]:
                continue
            os.replace(path, os.path.join(workdir, name))
    progress('Weekly format check passed', 100)
    notes.extend([f'{len(questions)} questions; {total} marks.', 'Subjects: ' + '; '.join((s.label for s in sections)), f"Format check passed ({len(layout['questions'])} writing pages; questions only: 10-mark questions first, then 15-mark)." if questions_only else f"Format check passed ({len(layout['answers'])} model-answer pages, {len(layout['questions'])} writing pages).", 'Writing space: 10 marks = 2 pages; 15 marks = 3 pages. Longer stems receive extra question pages.'])
    return (os.path.join(workdir, names[1 if questions_only else 0]), notes)
